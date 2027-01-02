fn u16_at(bytes: &[u8], offset: usize) -> usize {
    u16::from_le_bytes(bytes[offset..offset + 2].try_into().unwrap()) as usize
}

fn u32_at(bytes: &[u8], offset: usize) -> usize {
    u32::from_le_bytes(bytes[offset..offset + 4].try_into().unwrap()) as usize
}

pub fn is_complete(bytes: &[u8]) -> bool {
    const END_SIZE: usize = 22;
    let Some(last) = bytes.len().checked_sub(END_SIZE) else {
        return false;
    };
    for offset in (last.saturating_sub(u16::MAX as usize)..=last).rev() {
        let end = &bytes[offset..];
        if end.starts_with(b"PK\x05\x06") && u16_at(end, 20) == last - offset {
            return directory_is_complete(&bytes[..offset], end);
        }
    }
    false
}

fn directory_is_complete(body: &[u8], end: &[u8]) -> bool {
    let count = u16_at(end, 10);
    let size = u32_at(end, 12);
    let offset = u32_at(end, 16);
    if u32_at(end, 4) != 0
        || u16_at(end, 8) != count
        || offset.checked_add(size) != Some(body.len())
    {
        return false;
    }
    if count == 0 {
        return body.is_empty();
    }
    let (locals, mut directory) = body.split_at(offset);
    if !locals.starts_with(b"PK\x03\x04") {
        return false;
    }
    for _ in 0..count {
        if directory.len() < 46
            || !directory.starts_with(b"PK\x01\x02")
            || u16_at(directory, 34) != 0
        {
            return false;
        }
        let Some(local) = locals.get(u32_at(directory, 42)..) else {
            return false;
        };
        if local.len() < 30 || !local.starts_with(b"PK\x03\x04") {
            return false;
        }
        let data_offset = 30 + u16_at(local, 26) + u16_at(local, 28);
        if local
            .get(data_offset..)
            .is_none_or(|data| data.len() < u32_at(directory, 20))
        {
            return false;
        }
        let entry_size = 46 + u16_at(directory, 28) + u16_at(directory, 30) + u16_at(directory, 32);
        let Some(remaining) = directory.get(entry_size..) else {
            return false;
        };
        directory = remaining;
    }
    directory.is_empty()
}
