// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

//! Some utility functions to help with dealing with Compound File Binary (CFB)
//! format MS-CFB.

use std::borrow::Cow;
use std::cmp::min;

use encoding_rs::{Encoding, UTF_16BE, UTF_16LE};

use crate::utils::read_u16;

/// A Cfb specific error enum
#[derive(Debug)]
pub enum CfbError {
    /// The `cfb` crate rejected the file as a malformed or truncated compound
    /// file. The message is from the `cfb` crate.
    Malformed(std::io::Error),

    /// The named stream was not found in the compound file.
    StreamNotFound(String),

    /// A header field has an unexpected value.
    Invalid {
        /// The name of the field.
        name: &'static str,

        /// The expected value or values.
        expected: &'static str,

        /// The value found.
        found: u16,
    },

    /// The workbook code page is not a known encoding.
    CodePageNotFound(u16),
}

impl std::fmt::Display for CfbError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            CfbError::Malformed(e) => write!(f, "{e}"),
            CfbError::StreamNotFound(name) => write!(f, "Stream '{name}' not found"),
            CfbError::Invalid {
                name,
                expected,
                found,
            } => write!(f, "Invalid {name}, expecting {expected} found {found:X}"),
            CfbError::CodePageNotFound(e) => write!(f, "Codepage {e:X} not found"),
        }
    }
}

impl std::error::Error for CfbError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            CfbError::Malformed(e) => Some(e),
            _ => None,
        }
    }
}

impl CfbError {
    // Classify an error from the cfb crate. The crate reports a malformed or
    // truncated container through these kinds; any other kind is a genuine I/O
    // failure and is handed back unchanged.
    pub(crate) fn from_crate(e: std::io::Error) -> Result<CfbError, std::io::Error> {
        use std::io::ErrorKind::{InvalidData, InvalidInput, OutOfMemory, UnexpectedEof};
        match e.kind() {
            InvalidData | InvalidInput | OutOfMemory | UnexpectedEof => Ok(CfbError::Malformed(e)),
            _ => Err(e),
        }
    }
}

/// Decompresses stream
///
/// # Parameters
///
/// - `s`: The compressed stream bytes, starting at the 0x01 signature byte of
///   the compressed container.
///
/// # Errors
///
/// Returns [`CfbError::Invalid`] if the first byte of the stream is not the
/// 0x01 container signature.
///
/// # Panics
///
/// Panics if the stream is truncated or if a chunk header's signature bits
/// are not `0b011`.
///
pub fn decompress_stream(s: &[u8]) -> Result<Vec<u8>, CfbError> {
    const POWER_2: [usize; 16] = [
        1,
        1 << 1,
        1 << 2,
        1 << 3,
        1 << 4,
        1 << 5,
        1 << 6,
        1 << 7,
        1 << 8,
        1 << 9,
        1 << 10,
        1 << 11,
        1 << 12,
        1 << 13,
        1 << 14,
        1 << 15,
    ];

    let mut res = Vec::new();

    if s[0] != 0x01 {
        return Err(CfbError::Invalid {
            name: "signature",
            expected: "0x01",
            found: s[0] as u16,
        });
    }

    let mut i = 1;
    while i < s.len() {
        let chunk_header = read_u16(&s[i..]);
        i += 2;

        // each 'chunk' is 4096 wide, let's reserve that space
        let start = res.len();
        res.reserve(4096);

        let chunk_size = chunk_header & 0x0FFF;
        let chunk_signature = (chunk_header & 0x7000) >> 12;
        let chunk_flag = (chunk_header & 0x8000) >> 15;

        assert_eq!(chunk_signature, 0b011, "i={}, len={}", i, s.len());

        if chunk_flag == 0 {
            // uncompressed
            res.extend_from_slice(&s[i..i + 4096]);
            i += 4096;
        } else {
            let mut chunk_len = 0;
            let mut buf = [0u8; 4096];
            'chunk: loop {
                if i >= s.len() {
                    break;
                }

                let bit_flags = s[i];
                i += 1;
                chunk_len += 1;

                for bit_index in 0..8 {
                    if chunk_len > chunk_size {
                        break 'chunk;
                    }

                    if (bit_flags & (1 << bit_index)) == 0 {
                        // literal token
                        res.push(s[i]);
                        i += 1;
                        chunk_len += 1;
                    } else {
                        // copy token
                        let token = read_u16(&s[i..]);
                        i += 2;
                        chunk_len += 2;

                        let decomp_len = res.len() - start;
                        let bit_count = (4..16).find(|i| POWER_2[*i] >= decomp_len).unwrap();
                        let len_mask = 0xFFFF >> bit_count;
                        let mut len = (token & len_mask) as usize + 3;
                        let offset = ((token & !len_mask) >> (16 - bit_count)) as usize + 1;

                        while len > offset {
                            buf[..offset].copy_from_slice(&res[res.len() - offset..]);
                            res.extend_from_slice(&buf[..offset]);
                            len -= offset;
                        }
                        buf[..len]
                            .copy_from_slice(&res[res.len() - offset..res.len() - offset + len]);
                        res.extend_from_slice(&buf[..len]);
                    }
                }
            }
        }
    }
    Ok(res)
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsEncoding {
    encoding: &'static Encoding,
}

impl XlsEncoding {
    /// Create an [`XlsEncoding`] for a Windows codepage.
    ///
    /// # Parameters
    ///
    /// - `codepage`: The Windows codepage id from the workbook's `Codepage`
    ///   record, e.g. `1252`.
    ///
    /// # Errors
    ///
    /// Returns [`CfbError::CodePageNotFound`] if the codepage is not a
    /// known encoding.
    ///
    pub fn from_codepage(codepage: u16) -> Result<XlsEncoding, CfbError> {
        let e = codepage::to_encoding(codepage).ok_or(CfbError::CodePageNotFound(codepage))?;
        Ok(XlsEncoding { encoding: e })
    }

    fn high_byte(&self, high_byte: Option<bool>) -> Option<bool> {
        high_byte.or_else(|| {
            // Only UTF-16 uses compressed low-byte characters. Legacy multibyte
            // encodings consume their original bytes without inserted NULs.
            if self.encoding == UTF_16LE || self.encoding == UTF_16BE {
                Some(false)
            } else {
                None
            }
        })
    }

    /// Decode `len` characters from the start of `stream` and append them
    /// to `s`.
    ///
    /// The number of bytes a character takes depends on the encoding and the
    /// `high_byte` flag, so the count of characters decoded and the count of
    /// bytes consumes are both returned. Fewer than `len` characters are
    /// decoded when the stream is too short.
    ///
    /// # Parameters
    ///
    /// - `stream`: the bytes to decode, starting at the first character.
    /// - `len`: The number of characters to decode. For an encoding that
    ///   consumes its bytes as they are (see `high_byte`), this is a
    ///   byte count.
    /// - `s`: The string the decoded characters are appended to.
    /// - `high_byte`: The "high byte" flag of a BIFF Unicode string.
    ///     - `Some(true)` means each character is a two-byte UTF-16 code unit.
    ///     - `Some(false)` means each character is one byte, the low byte of a
    ///       code unit whose high byte is 0x00.
    ///     - `None` means the record has no such flag: a UTF-16 encoding is
    ///       treated as `Some(false)`, and any other encoding consumes the
    ///       bytes as they are, without inserted high bytes.
    ///
    /// Returns `(character, bytes)`: the number of characters counted toward
    /// `len` and the number of bytes consumed from `stream`.
    ///
    pub fn decode_to(
        &self,
        stream: &[u8],
        len: usize,
        s: &mut String,
        high_byte: Option<bool>,
    ) -> (usize, usize) {
        let (l, ub, bytes) = match self.high_byte(high_byte) {
            None => {
                let l = min(stream.len(), len);
                (l, l, Cow::Borrowed(&stream[..l]))
            }
            // BIFF8 strings are UTF-16LE, whatever the CODEPAGE record says.
            Some(false) => {
                // Each byte is a UTF-16LE code unit with a 0x00 high byte,
                // which is the char with the same value. A BOM cannot occur.
                let l = min(stream.len(), len);
                s.extend(stream[..l].iter().map(|&b| char::from(b)));
                return (l, l);
            }
            Some(true) => {
                let l = min(stream.len() / 2, len);
                let bytes = &stream[..2 * l];
                s.push_str(&UTF_16LE.decode_without_bom_handling(bytes).0);
                return (l, 2 * l);
            }
        };

        s.push_str(&self.encoding.decode_without_bom_handling(&bytes).0);
        (l, ub)
    }

    /// Decode a whole byte stream with this encoding.
    ///
    /// Malformed byte sequences are replaced with U+FFFD
    ///
    /// # Parameters
    ///
    /// - 'stream': The bytes to decode.
    ///
    pub fn decode_all(&self, stream: &[u8]) -> String {
        self.encoding.decode(stream).0.into_owned()
    }
}

#[cfg(test)]
mod encoding_test {
    use super::XlsEncoding;

    #[test]
    fn legacy_multibyte_strings_keep_the_original_bytes() {
        for (codepage, bytes, expected) in [
            (932, &[0x93, 0xfa, 0x96, 0x7b][..], "日本"),
            (936, &[0xd6, 0xd0, 0xce, 0xc4][..], "中文"),
            (950, &[0xa4, 0xa4, 0xa4, 0xe5][..], "中文"),
            (951, &[0xa4, 0xa4, 0xa4, 0xe5][..], "中文"),
            (1252, &[b'c', b'a', b'f', 0xe9][..], "café"),
            (65001, "日本".as_bytes(), "日本"),
        ] {
            let encoding = XlsEncoding::from_codepage(codepage).unwrap();
            let mut value = String::from("prefix:");
            assert_eq!(
                encoding.decode_to(bytes, bytes.len(), &mut value, None),
                (bytes.len(), bytes.len())
            );
            assert_eq!(value, format!("prefix:{expected}"), "{codepage}");
        }
    }

    #[test]
    fn unicode_flags_and_truncated_legacy_input_keep_consumption_counts() {
        let encoding = XlsEncoding::from_codepage(1200).unwrap();
        for (bytes, flag) in [
            (b"A".as_slice(), None),
            (b"A".as_slice(), Some(false)),
            (b"A\0".as_slice(), Some(true)),
        ] {
            let mut value = String::new();
            assert_eq!(
                encoding.decode_to(bytes, 1, &mut value, flag),
                (1, bytes.len())
            );
            assert_eq!(value, "A");
        }
        let mut value = String::new();
        assert_eq!(
            XlsEncoding::from_codepage(932)
                .unwrap()
                .decode_to(&[0x80, 0xe9], 9, &mut value, None),
            (2, 2)
        );
        assert_eq!(value, "\u{80}\u{fffd}");
    }

    #[test]
    fn biff8_strings_are_utf16_whatever_the_codepage() {
        for codepage in [1252, 932] {
            let encoding = XlsEncoding::from_codepage(codepage).unwrap();
            for (bytes, flag) in [
                (&[0xc5, b'r'][..], Some(false)),
                (&[0xc5, 0x00, b'r', 0x00][..], Some(true)),
            ] {
                let mut value = String::new();
                assert_eq!(
                    encoding.decode_to(bytes, 2, &mut value, flag),
                    (2, bytes.len())
                );
                assert_eq!(value, "År", "{codepage} {flag:?}");
            }
        }
    }
}
