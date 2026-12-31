use std::{
    collections::BTreeMap,
    fmt::{self, Write},
};

#[derive(Clone, Debug, PartialEq)]
pub enum J {
    Null,
    Bool(bool),
    Num(String),
    Str(String),
    Arr(Vec<J>),
    Obj(BTreeMap<String, J>),
}
pub fn obj<const N: usize>(entries: [(&str, J); N]) -> J {
    J::Obj(
        entries
            .into_iter()
            .map(|(key, value)| (key.into(), value))
            .collect(),
    )
}
pub fn s(value: impl Into<String>) -> J {
    J::Str(value.into())
}
pub fn n(value: impl ToString) -> J {
    J::Num(value.to_string())
}
impl J {
    pub fn get(&self, key: &str) -> Option<&J> {
        if let Self::Obj(map) = self {
            map.get(key)
        } else {
            None
        }
    }
    pub fn str(&self) -> Option<&str> {
        if let Self::Str(value) = self {
            Some(value)
        } else {
            None
        }
    }
    pub fn uint(&self) -> Option<u64> {
        if let Self::Num(value) = self {
            value.parse().ok()
        } else {
            None
        }
    }
}
impl fmt::Display for J {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Null => out.write_str("null"),
            Self::Bool(value) => write!(out, "{value}"),
            Self::Num(value) => out.write_str(value),
            Self::Str(value) => {
                out.write_char('"')?;
                for ch in value.chars() {
                    match ch {
                        '"' => out.write_str("\\\"")?,
                        '\\' => out.write_str("\\\\")?,
                        '\0'..='\u{1f}' => write!(out, "\\u{:04x}", ch as u32)?,
                        _ => out.write_char(ch)?,
                    }
                }
                out.write_char('"')
            }
            Self::Arr(values) => {
                out.write_char('[')?;
                for (idx, value) in values.iter().enumerate() {
                    if idx > 0 {
                        out.write_char(',')?;
                    }
                    write!(out, "{value}")?;
                }
                out.write_char(']')
            }
            Self::Obj(values) => {
                out.write_char('{')?;
                for (idx, (key, value)) in values.iter().enumerate() {
                    if idx > 0 {
                        out.write_char(',')?;
                    }
                    write!(out, "{}:{value}", s(key))?;
                }
                out.write_char('}')
            }
        }
    }
}

pub fn parse(input: &str) -> Option<J> {
    let mut parser = Parser(input);
    let value = parser.value(0)?;
    parser.space();
    parser.0.is_empty().then_some(value)
}
struct Parser<'a>(&'a str);
impl Parser<'_> {
    fn space(&mut self) {
        self.0 = self.0.trim_start_matches([' ', '\n', '\r', '\t']);
    }
    fn eat(&mut self, token: &str) -> bool {
        if let Some(rest) = self.0.strip_prefix(token) {
            self.0 = rest;
            true
        } else {
            false
        }
    }
    fn ch(&mut self) -> Option<char> {
        let ch = self.0.chars().next()?;
        self.0 = &self.0[ch.len_utf8()..];
        Some(ch)
    }
    fn hex(&mut self) -> Option<u16> {
        let digits = self.0.get(..4)?;
        if !digits.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return None;
        }
        self.0 = &self.0[4..];
        u16::from_str_radix(digits, 16).ok()
    }
    fn string(&mut self) -> Option<String> {
        if !self.eat("\"") {
            return None;
        }
        let mut result = String::new();
        loop {
            match self.ch()? {
                '"' => return Some(result),
                '\0'..='\u{1f}' => return None,
                '\\' => result.push(match self.ch()? {
                    ch @ ('"' | '\\' | '/') => ch,
                    'b' => '\u{8}',
                    'f' => '\u{c}',
                    'n' => '\n',
                    'r' => '\r',
                    't' => '\t',
                    'u' => {
                        let high = self.hex()?;
                        if (0xd800..=0xdbff).contains(&high) {
                            if !self.eat("\\u") {
                                return None;
                            }
                            let low = self.hex()?;
                            if !(0xdc00..=0xdfff).contains(&low) {
                                return None;
                            }
                            char::from_u32(
                                0x10000 + ((high as u32 - 0xd800) << 10) + (low as u32 - 0xdc00),
                            )?
                        } else {
                            char::from_u32(high.into())?
                        }
                    }
                    _ => return None,
                }),
                ch => result.push(ch),
            }
        }
    }
    fn digits(&mut self) -> bool {
        let count = self.0.bytes().take_while(u8::is_ascii_digit).count();
        self.0 = &self.0[count..];
        count > 0
    }
    fn value(&mut self, depth: usize) -> Option<J> {
        if depth >= 64 {
            return None;
        }
        self.space();
        if self.eat("null") {
            Some(J::Null)
        } else if self.eat("true") {
            Some(J::Bool(true))
        } else if self.eat("false") {
            Some(J::Bool(false))
        } else if self.0.starts_with('"') {
            Some(s(self.string()?))
        } else if self.eat("[") {
            let mut values = Vec::new();
            self.space();
            if !self.eat("]") {
                loop {
                    values.push(self.value(depth + 1)?);
                    self.space();
                    if self.eat("]") {
                        break;
                    }
                    if !self.eat(",") {
                        return None;
                    }
                }
            }
            Some(J::Arr(values))
        } else if self.eat("{") {
            let mut values = BTreeMap::new();
            self.space();
            if !self.eat("}") {
                loop {
                    self.space();
                    let key = self.string()?;
                    self.space();
                    if !self.eat(":") {
                        return None;
                    }
                    if values.insert(key, self.value(depth + 1)?).is_some() {
                        return None;
                    }
                    self.space();
                    if self.eat("}") {
                        break;
                    }
                    if !self.eat(",") {
                        return None;
                    }
                }
            }
            Some(J::Obj(values))
        } else {
            let start = self.0;
            self.eat("-");
            if !self.eat("0") && !self.digits() {
                return None;
            }
            if self.eat(".") && !self.digits() {
                return None;
            }
            if self.eat("e") || self.eat("E") {
                if !self.eat("+") {
                    self.eat("-");
                }
                if !self.digits() {
                    return None;
                }
            }
            Some(J::Num(start[..start.len() - self.0.len()].into()))
        }
    }
}
