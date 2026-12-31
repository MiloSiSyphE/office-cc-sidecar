//! portable-pty 0.9 requests PSEUDOCONSOLE_INHERIT_CURSOR. A new xterm is
//! always at row 1, column 1. Answer the startup DSR in the native reader,
//! independently of CreateProcessW, ResizePseudoConsole and WebView IPC.
//! All later DSRs belong to xterm, which knows the current cursor position.
use std::io::{self, Read};

const QUERY: &[u8] = b"\x1b[6n";
const RESPONSE: &[u8] = b"\x1b[1;1R";

pub fn pump(
    mut input: impl Read,
    mut respond: impl FnMut(&[u8]) -> bool,
    mut forward: impl FnMut(Vec<u8>) -> bool,
) {
    let mut buffer = [0u8; 8192];
    let mut carry = Vec::new();
    let mut startup = true;
    let mut connected = true;
    loop {
        let len = match input.read(&mut buffer) {
            Ok(0) => break,
            Ok(n) => n,
            Err(e) if e.kind() == io::ErrorKind::Interrupted => continue,
            Err(_) => break,
        };
        // ClosePseudoConsole can write final frames. A disappearing webview
        // must not stop the read loop while the native output pipe is open.
        if !connected {
            continue;
        }
        let mut data = std::mem::take(&mut carry);
        data.extend_from_slice(&buffer[..len]);
        if startup {
            // ConPTY can send mode-setting sequences before the query. Do not
            // intercept an application-generated query after printable output.
            let mut offset = 0;
            while offset < data.len() {
                let rest = &data[offset..];
                if rest.starts_with(QUERY) {
                    if respond(RESPONSE) {
                        data.drain(offset..offset + QUERY.len());
                    }
                    startup = false;
                    break;
                }
                if rest[0] != 0x1b || (rest.len() >= 2 && rest[1] != b'[') {
                    startup = false;
                    break;
                }
                let end = rest
                    .iter()
                    .enumerate()
                    .skip(2)
                    .find(|(_, b)| (0x40..=0x7e).contains(*b))
                    .map(|(i, _)| i);
                if let Some(i) = end {
                    offset += i + 1;
                } else {
                    if rest.len() <= 64 {
                        carry = data.split_off(offset);
                    } else {
                        startup = false;
                    }
                    break;
                }
            }
        }
        if !data.is_empty() {
            connected = forward(data);
        }
    }
    if connected && !carry.is_empty() {
        forward(carry);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Read};

    #[test]
    fn responds_once_across_every_chunk_boundary() {
        let prefix = b"\x1b[?9001h\x1b[?1004h";
        let suffix = "中文\x1b[6n".as_bytes();
        let bytes = [prefix.as_slice(), QUERY, suffix].concat();
        for split in 0..=bytes.len() {
            let mut reply = Vec::new();
            let mut output = Vec::new();
            pump(
                (&bytes[..split]).chain(&bytes[split..]),
                |b| {
                    reply.extend_from_slice(b);
                    true
                },
                |b| {
                    output.extend(b);
                    true
                },
            );
            assert_eq!(reply, RESPONSE);
            assert_eq!(output, [prefix.as_slice(), suffix].concat());
        }
    }

    #[test]
    fn application_query_and_truncated_prefix_are_preserved() {
        for bytes in [
            b"abc\x1b[6n".as_slice(),
            b"\x1b[6",
            b"\x1b[?25h\x1b[",
            b"\x1b]0;console\x07",
        ] {
            let mut output = Vec::new();
            pump(
                bytes,
                |_| panic!("no native response"),
                |data| {
                    output.extend(data);
                    true
                },
            );
            assert_eq!(output, bytes);
        }
    }

    #[test]
    fn broken_ipc_still_drains_output() {
        let mut input = Cursor::new(vec![b'A'; 48000]);
        let mut sent = 0;
        pump(
            &mut input,
            |_| false,
            |_| {
                sent += 1;
                false
            },
        );
        assert_eq!(sent, 1);
        assert_eq!(input.position(), 48000);
    }

    #[test]
    fn failed_native_response_is_forwarded() {
        let mut output = Vec::new();
        pump(
            QUERY,
            |_| false,
            |data| {
                output.extend(data);
                true
            },
        );
        assert_eq!(output, QUERY);
    }
}
