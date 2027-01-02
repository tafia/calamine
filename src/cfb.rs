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
    /// file, or a compressed stream within it is malformed or truncated.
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

/// Build a `CfbError::Malformed` error from an I/O error kind and message.
fn malformed_stream(kind: std::io::ErrorKind, message: &'static str) -> CfbError {
    CfbError::Malformed(std::io::Error::new(kind, message))
}

/// Decompresses an MS-OVBA compressed stream.
pub fn decompress_stream(s: &[u8]) -> Result<Vec<u8>, CfbError> {
    const CHUNK_SIZE: usize = 4096;

    let mut res = Vec::new();

    let Some(&signature) = s.first() else {
        return Err(malformed_stream(
            std::io::ErrorKind::UnexpectedEof,
            "empty compressed stream",
        ));
    };
    if signature != 0x01 {
        return Err(CfbError::Invalid {
            name: "signature",
            expected: "0x01",
            found: u16::from(signature),
        });
    }

    let mut i = 1;
    while i < s.len() {
        let Some(header_bytes) = s.get(i..i + 2) else {
            return Err(malformed_stream(
                std::io::ErrorKind::UnexpectedEof,
                "truncated chunk header",
            ));
        };
        let chunk_header = read_u16(header_bytes);
        i += 2;

        let chunk_size = (chunk_header & 0x0FFF) as usize;
        let chunk_signature = (chunk_header & 0x7000) >> 12;
        let chunk_flag = (chunk_header & 0x8000) >> 15;

        if chunk_signature != 0b011 {
            return Err(CfbError::Invalid {
                name: "chunk signature",
                expected: "0b011",
                found: chunk_signature,
            });
        }

        if chunk_flag == 0 {
            // An uncompressed chunk always contains 4096 raw bytes.
            let Some(chunk) = s.get(i..i + CHUNK_SIZE) else {
                return Err(malformed_stream(
                    std::io::ErrorKind::UnexpectedEof,
                    "truncated uncompressed chunk",
                ));
            };
            res.extend_from_slice(chunk);
            i += CHUNK_SIZE;
        } else {
            // The header stores the compressed chunk data length minus one, and
            // the last chunk can end before the size in its header.
            let end = min(s.len(), i + chunk_size + 1);
            let chunk = &s[i..end];
            i = end;

            // Each decompressed chunk is at most 4096 bytes.
            let start = res.len();
            res.reserve(CHUNK_SIZE);

            let mut pos = 0;
            while pos < chunk.len() {
                let bit_flags = chunk[pos];
                pos += 1;

                for bit_index in 0..8 {
                    if pos >= chunk.len() {
                        break;
                    }

                    if (bit_flags & (1 << bit_index)) == 0 {
                        // Literal token.
                        if res.len() - start >= CHUNK_SIZE {
                            return Err(malformed_stream(
                                std::io::ErrorKind::InvalidData,
                                "decompressed chunk exceeds 4096 bytes",
                            ));
                        }
                        res.push(chunk[pos]);
                        pos += 1;
                    } else {
                        // Copy token.
                        let Some(token_bytes) = chunk.get(pos..pos + 2) else {
                            return Err(malformed_stream(
                                std::io::ErrorKind::UnexpectedEof,
                                "truncated copy token",
                            ));
                        };
                        let token = read_u16(token_bytes);
                        pos += 2;

                        let decomp_len = res.len() - start;
                        if decomp_len == 0 || decomp_len >= CHUNK_SIZE {
                            return Err(malformed_stream(
                                std::io::ErrorKind::InvalidData,
                                "invalid copy token position",
                            ));
                        }
                        let bit_count = (usize::BITS - (decomp_len - 1).leading_zeros()).max(4);
                        let len_mask = 0xFFFFu16 >> bit_count;
                        let mut len = usize::from(token & len_mask) + 3;
                        let offset = usize::from((token & !len_mask) >> (16 - bit_count)) + 1;

                        if offset > decomp_len || decomp_len + len > CHUNK_SIZE {
                            return Err(malformed_stream(
                                std::io::ErrorKind::InvalidData,
                                "copy token out of chunk bounds",
                            ));
                        }

                        while len > offset {
                            let copy_start = res.len() - offset;
                            res.extend_from_within(copy_start..);
                            len -= offset;
                        }
                        let copy_start = res.len() - offset;
                        res.extend_from_within(copy_start..copy_start + len);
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

#[cfg(test)]
mod tests {
    use super::{decompress_stream, CfbError};

    #[test]
    fn test_all_decompress_stream_chunk_ending_on_full_flag_group() {
        // Test that a compressed chunk whose last flag group contains all 8
        // tokens stops at the chunk boundary and does not consume the first
        // byte of the following chunk header. See issue #481.
        //
        // Chunk 1: 10 data bytes (CompressedChunkSize = 9, header = 0xB009).
        // Flag byte 0x80: 7 literals ("ABCDEFG") followed by 1 copy token
        // (offset = 1, len = 4089 -> encoded 0x0FF6), totaling 4096 bytes.
        // Chunk 2: 4 data bytes (CompressedChunkSize = 3, header = 0xB003).
        // Flag byte 0x00: 3 literals ("xyz").
        let stream = [
            0x01, // Container signature.
            0x09, 0xB0, // Chunk 1 header (compressed, signature 0b011, size 9).
            0x80, // Flag byte: bits 0..=6 literal, bit 7 copy.
            b'A', b'B', b'C', b'D', b'E', b'F', b'G', // 7 literals.
            0xF6, 0x0F, // Copy token: bit_count=4, offset=1, len=4089.
            0x03, 0xB0, // Chunk 2 header (compressed, signature 0b011, size 3).
            0x00, // Flag byte: 3 literals.
            b'x', b'y', b'z',
        ];

        let mut expected = b"ABCDEFG".to_vec();
        expected.resize(4096, b'G');
        expected.extend_from_slice(b"xyz");

        let decompressed = decompress_stream(&stream).unwrap();
        assert_eq!(decompressed, expected);
    }

    #[test]
    fn test_all_decompress_stream_raw_and_overlapping_copy() {
        // Test empty container, uncompressed raw chunk, and overlapping copy
        // tokens (where copy length exceeds offset).
        assert_eq!(decompress_stream(&[0x01]).unwrap(), Vec::<u8>::new());

        let mut stream = vec![0x01, 0xFF, 0x3F];
        let raw_chunk = vec![0x5Au8; 4096];
        stream.extend_from_slice(&raw_chunk);
        // Chunk 2: flag 0x04 -> 2 literals ("AB") + copy token (offset=2, len=7 -> "ABABABA").
        // With decomp_len=2, bit_count=4: offset-1=1 (1 << 12 = 0x1000), len-3=4 -> 0x1004.
        stream.extend_from_slice(&[0x04, 0xB0, 0x04, b'A', b'B', 0x04, 0x10]);

        let mut expected = raw_chunk;
        expected.extend_from_slice(b"ABABABABA");
        assert_eq!(decompress_stream(&stream).unwrap(), expected);
    }

    #[test]
    fn test_all_decompress_stream_short_final_chunk() {
        // Test that a final compressed chunk shorter than the size in its
        // header is decompressed up to the end of the stream per MS-OVBA
        // 2.4.1.3.2.
        let stream = [0x01, 0x05, 0xB0, 0x00, b'A'];
        assert_eq!(decompress_stream(&stream).unwrap(), b"A");
    }

    #[test]
    fn test_all_decompress_stream_malformed_inputs_return_error() {
        // Test that empty, truncated, and out-of-bounds compressed streams
        // return errors instead of panicking.

        // Empty stream.
        assert!(matches!(
            decompress_stream(&[]),
            Err(CfbError::Malformed(_))
        ));

        // Invalid container signature.
        assert!(matches!(
            decompress_stream(&[0x02]),
            Err(CfbError::Invalid {
                name: "signature",
                found: 0x02,
                ..
            })
        ));

        // Truncated chunk header (only 1 byte).
        assert!(matches!(
            decompress_stream(&[0x01, 0x00]),
            Err(CfbError::Malformed(_))
        ));

        // Invalid chunk signature (0b000 instead of 0b011).
        assert!(matches!(
            decompress_stream(&[0x01, 0x00, 0x80]),
            Err(CfbError::Invalid {
                name: "chunk signature",
                found: 0,
                ..
            })
        ));

        // Truncated uncompressed chunk (fewer than 4096 bytes).
        assert!(matches!(
            decompress_stream(&[0x01, 0xFF, 0x3F, b'A']),
            Err(CfbError::Malformed(_))
        ));

        // Truncated copy token (1 byte left in the chunk).
        assert!(matches!(
            decompress_stream(&[0x01, 0x02, 0xB0, 0x02, b'A', 0x00]),
            Err(CfbError::Malformed(_))
        ));

        // Copy token before any literal in the first chunk.
        assert!(matches!(
            decompress_stream(&[0x01, 0x02, 0xB0, 0x01, 0x00, 0x00]),
            Err(CfbError::Malformed(_))
        ));

        // Copy token in a second chunk whose offset reaches back into the first chunk.
        let mut cross_chunk = vec![0x01, 0xFF, 0x3F];
        cross_chunk.extend_from_slice(&[b'A'; 4096]);
        // Chunk 2: 1 literal ('B'), then copy token with offset=2 (> decomp_len=1).
        cross_chunk.extend_from_slice(&[0x03, 0xB0, 0x02, b'B', 0x00, 0x10]);
        assert!(matches!(
            decompress_stream(&cross_chunk),
            Err(CfbError::Malformed(_))
        ));

        // Compressed chunk that exceeds 4096 decompressed bytes via copy token.
        // 1 literal ('A') + copy token with offset=1, len=4096 (0x0FFD) -> 4097 bytes.
        assert!(matches!(
            decompress_stream(&[0x01, 0x03, 0xB0, 0x02, b'A', 0xFD, 0x0F]),
            Err(CfbError::Malformed(_))
        ));

        // Compressed chunk that exceeds 4096 decompressed bytes via trailing literal.
        // 1 literal ('A') + copy token (offset=1, len=4095 -> 4096 bytes) + 1 literal ('B').
        assert!(matches!(
            decompress_stream(&[0x01, 0x04, 0xB0, 0x02, b'A', 0xFC, 0x0F, b'B']),
            Err(CfbError::Malformed(_))
        ));
    }
}
