"""Run against an integrated OfficeGit build: python tests/fullstack_e2e.py [--exe PATH].

Requires Python 3.12, openpyxl and python-pptx. Only synthetic files are used.
"""

import argparse
from contextlib import contextmanager
import hashlib
import json
import os
from pathlib import Path
from queue import Empty, Queue
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
from threading import Thread
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urlsplit
from urllib.request import HTTPRedirectHandler, ProxyHandler, Request, build_opener
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from pptx import Presentation

REPO = Path(__file__).resolve().parents[1]
TIMEOUT = 30
EXTERNAL_URL = re.compile(r"https?://[^\s'\"<>]+|(?<![:\w/])//[\w-]+(?:\.[\w-]+)+(?=[:/\s'\"<>)]|$)", re.I)
SVG_NAMESPACE = "http://www.w3.org/2000/svg"


def require(condition, message):
    if not condition:
        raise AssertionError(message)


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


class Client:
    def __init__(self, url, token):
        self.url = url
        self.token = token
        self.opener = build_opener(ProxyHandler({}), NoRedirect())

    def request(self, route, *, query=None, body=None, authenticated=True, expected=(200,)):
        target = self.url + route + ("?" + urlencode(query) if query else "")
        headers = {}
        if body is not None:
            headers["Content-Type"] = "application/json"
            if authenticated:
                headers["X-OfficeGit-Token"] = self.token
        request = Request(target, None if body is None else json.dumps(body).encode(), headers)
        label = f"{request.get_method()} {route}"
        try:
            response = self.opener.open(request, timeout=TIMEOUT)
        except HTTPError as error:
            response = error
        except (URLError, TimeoutError) as error:
            raise AssertionError(f"{label}: {error}") from error
        with response:
            data = response.read()
            require(response.code in expected,
                    f"{label}: expected HTTP {expected}, got {response.code}: {data[:500]!r}")
            return data

    def api(self, route, **kwargs):
        raw = self.request("/api/" + route, **kwargs)
        try:
            result = json.loads(raw)
        except ValueError as error:
            raise AssertionError(f"/api/{route}: invalid JSON: {raw[:500]!r}") from error
        require(isinstance(result, dict) and result.get("v") == 1
                and result.get("ok") is True and "data" in result,
                f"/api/{route}: expected successful v1 response, got {result!r}")
        return result["data"]


@contextmanager
def serve(exe, workspace, ui_dir):
    env = dict(os.environ, OFFICEGIT_PYTHON=sys.executable)
    with subprocess.Popen(
        [str(exe), "serve", "--workspace", str(workspace), "--port", "0", "--ui-dir", str(ui_dir)],
        cwd=REPO, env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
        text=True, encoding="utf-8", errors="replace",
    ) as process:
        first_line = Queue(maxsize=1)

        def read_stdout():
            first_line.put(process.stdout.readline())
            for _line in process.stdout:
                pass

        reader = Thread(target=read_stdout, daemon=True)
        reader.start()
        try:
            try:
                line = first_line.get(timeout=TIMEOUT)
            except Empty as error:
                raise AssertionError("Timed out waiting for OfficeGit startup JSON") from error
            require(line, f"OfficeGit closed stdout before startup (exit={process.poll()})")
            try:
                ready = json.loads(line)
                url = ready["url"]
                token = ready["token"]
                parsed = urlsplit(url)
                require(ready.get("ready") is True and isinstance(token, str) and token.strip()
                        and parsed.scheme == "http" and parsed.hostname == "127.0.0.1"
                        and parsed.port and url == f"http://127.0.0.1:{parsed.port}",
                        "Invalid OfficeGit startup endpoint or token")
            except (TypeError, KeyError, ValueError, AttributeError) as error:
                raise AssertionError("Invalid OfficeGit startup JSON") from error
            yield Client(url, token)
        finally:
            if process.poll() is None:
                process.terminate()
            try:
                process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait(timeout=5)
            reader.join(timeout=5)


def write_visio(path):
    visio_ns = "http://schemas.microsoft.com/office/visio/2012/main"
    office_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_ns = "http://schemas.openxmlformats.org/package/2006"
    rel_prefix = "http://schemas.microsoft.com/visio/2010/relationships"
    parts = {
        "/visio/document.xml": ("drawing.main", f'<VisioDocument xmlns="{visio_ns}"/>'),
        "/visio/pages/pages.xml": ("pages", f'<Pages xmlns="{visio_ns}" xmlns:r="{office_rel_ns}">'
                                   '<Page ID="0" Name="Main"><Rel r:id="rId1"/></Page></Pages>'),
        "/visio/pages/page1.xml": ("page", f'<PageContents xmlns="{visio_ns}"><Shapes>'
                                   '<Shape ID="1" Name="Node"><Cell N="PinX" V="2"/>'
                                   '<Cell N="PinY" V="3"/><Text>OfficeGit</Text></Shape>'
                                   '</Shapes></PageContents>'),
    }
    with ZipFile(path, "w", ZIP_DEFLATED) as package:
        overrides = "".join(f'<Override PartName="{part}" ContentType="application/vnd.ms-visio.{kind}+xml"/>'
                            for part, (kind, _) in parts.items())
        package.writestr("[Content_Types].xml", f'<Types xmlns="{package_ns}/content-types">'
                         '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                         f'{overrides}</Types>')
        for part, (_, content) in parts.items():
            package.writestr(part.lstrip("/"), content)
        for name, kind, target in (
            ("_rels/.rels", "document", "visio/document.xml"),
            ("visio/_rels/document.xml.rels", "pages", "pages/pages.xml"),
            ("visio/pages/_rels/pages.xml.rels", "page", "page1.xml"),
        ):
            package.writestr(name, f'<Relationships xmlns="{package_ns}/relationships">'
                             f'<Relationship Id="rId1" Type="{rel_prefix}/{kind}" Target="{target}"/>'
                             '</Relationships>')


def fixtures(workspace):
    sheet, slides, diagram = (workspace / name for name in ("trial.xlsx", "trial.pptx", "trial.vsdx"))
    book = Workbook()
    book.active.append(["ID", "Value", "Formula"])
    book.active.append(["sample", 10, "=B2*2"])
    book.save(sheet)
    book.close()
    deck = Presentation()
    deck.slides.add_slide(deck.slide_layouts[0]).shapes.title.text = "OfficeGit trial"
    deck.save(slides)
    write_visio(diagram)
    return sheet, slides, diagram


def edit_sheet(path, value, formula):
    book = load_workbook(path)
    try:
        book.active["B2"] = value
        book.active["C2"] = formula
        book.save(path)
    finally:
        book.close()


def verify_diff(result, label):
    changes = result.get("changes")
    require(isinstance(changes, list), f"{label}: missing changes array")
    for kind, cell in (("value_change", "B2"), ("formula_change", "C2")):
        require(any(change.get("kind") == kind and change.get("before_cell") == cell
                    and change.get("after_cell") == cell
                    and change.get("before") != change.get("after") for change in changes),
                f"{label}: no {kind} for {cell}: {changes!r}")


def digest(data):
    return hashlib.sha256(data).hexdigest()


def verify_static(client):
    for route in ("/", "/styles.css", "/app.js"):
        text = client.request(route).decode("utf-8")
        require(text.strip(), f"GET {route}: empty static asset")
        external = [match.group() for match in EXTERNAL_URL.finditer(text)
                    if match.group() != SVG_NAMESPACE]
        require(not external, f"GET {route}: external URL(s): {external!r}")


def workflow(client, paths, remote):
    sheet = paths[0]
    document = {"path": str(sheet)}

    def commit(file, message, parent):
        revision = client.api("commit", body={"path": str(file), "message": message,
                                              "expectedHead": parent})
        require(revision.get("parent") == parent and revision.get("rev_id")
                and revision.get("digest_sha256") == digest(file.read_bytes()),
                f"{file.name} {message}: incorrect revision metadata: {revision!r}")
        return revision["rev_id"]

    identities = {file: client.api("add", body={"path": str(file)})["documentId"] for file in paths}
    require(len(set(identities.values())) == len(paths), "add: duplicate document IDs")
    documents = client.api("documents")["documents"]
    require(set(identities.values()) <= {item["documentId"] for item in documents},
            f"documents: missing registered files: {documents!r}")
    for file in paths:
        status = client.api("status", query={"path": str(file)})
        require(status.get("documentId") == identities[file] and status.get("head") is None,
                f"{file.name}: incorrect initial status: {status!r}")
        if file != sheet:
            commit(file, "v1", None)
    client.request("/api/commit", body={**document, "message": "must not commit"},
                   authenticated=False, expected=(403,))
    client.request("/../Cargo.toml", expected=(400, 403, 404))
    print("PASS: static assets, document registration and HTTP safety checks", flush=True)

    v1_bytes = sheet.read_bytes()
    v1 = commit(sheet, "v1", None)
    edit_sheet(sheet, 20, "=B2*3")
    verify_diff(client.api("working-diff", query=document), "working diff")
    v2 = commit(sheet, "v2", v1)
    v2_bytes = sheet.read_bytes()
    verify_diff(client.api("diff", query={**document, "from": v1, "to": v2}), "v1 to v2")
    print("PASS: working and committed Excel semantic diffs", flush=True)

    feature = {**document, "name": "feat/test"}
    client.api("branch/create", body=feature)
    client.api("branch/switch", body={**feature, "assumeClosed": True})
    status = client.api("status", query=document)
    require((status.get("branch"), status.get("head")) == ("feat/test", v2),
            f"feature branch did not start at v2: {status!r}")
    edit_sheet(sheet, 30, "=B2*4")
    v3 = commit(sheet, "v3", v2)
    log = client.api("log", query=document)["revisions"]
    branches = {entry["rev_id"]: entry.get("branch") for entry in log}
    require(branches == {v1: "main", v2: "main", v3: "feat/test"},
            f"log: incorrect branch history: {branches!r}")
    client.api("branch/switch", body={**document, "name": "main", "assumeClosed": True})
    status = client.api("status", query=document)
    require((status.get("branch"), status.get("head"), status.get("diskState")) == ("main", v2, "clean")
            and sheet.read_bytes() == v2_bytes, f"switch to main did not restore v2: {status!r}")
    print("PASS: branch history and switch back to main", flush=True)

    restore = {**document, "rev": v1}
    preview = client.api("restore/preview", body=restore)
    require(preview.get("binding", {}).get("targetDigest") == digest(v1_bytes)
            and sheet.read_bytes() == v2_bytes, "restore preview target or disk content is incorrect")
    client.api("restore/apply", body={**restore, "previewId": preview["previewId"], "assumeClosed": True})
    restored = sheet.read_bytes()
    require(digest(restored) == digest(v1_bytes) and restored == v1_bytes,
            "restore did not reproduce the original v1 bytes")
    print("PASS: restore preview is read-only and apply restores exact v1 bytes", flush=True)

    client.api("remote/set", body={**document, "url": str(remote)})
    client.api("remote/push", body=document)
    require(any(entry.is_file() for entry in remote.rglob("*")), "remote push wrote no files")
    client.api("remote/pull", body=document)
    require(sheet.read_bytes() == restored, "remote pull overwrote local working content")
    print("PASS: local remote set, push and pull", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--exe", type=Path, default=REPO / "target" / "debug" / "officegit.exe")
    parser.add_argument("--ui-dir", type=Path, default=REPO / "ui")
    args = parser.parse_args()
    exe, ui_dir = args.exe.resolve(), args.ui_dir.resolve()
    if not exe.is_file():
        parser.error(f"OfficeGit executable not found: {exe}; provide an integrated build via --exe")
    if not ui_dir.is_dir():
        parser.error(f"OfficeGit UI directory not found: {ui_dir}")
    with TemporaryDirectory(prefix="officegit-e2e-") as temp:
        workspace, remote = Path(temp) / "workspace", Path(temp) / "remote"
        workspace.mkdir()
        remote.mkdir()
        paths = fixtures(workspace)
        with serve(exe, workspace, ui_dir) as client:
            verify_static(client)
            workflow(client, paths, remote)
    print("PASS: OfficeGit full-stack E2E")


if __name__ == "__main__":
    main()
