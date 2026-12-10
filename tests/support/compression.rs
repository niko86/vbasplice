//! Compressed containers whose bytes come from somewhere other than the
//! codec: the worked examples of [MS-OVBA] 3.2, and chunks written out by
//! hand from the structures of 2.4.1.1 and the bit-split table of
//! 2.4.1.3.19.
//!
//! Plain data with no `vbasplice` in it, so that both sides can hold the
//! codec to it: `tests/compression.rs` at the public seam, and the unit
//! tests of the crate-private compressor, which reach this file by path.

#![allow(dead_code, reason = "each suite that includes this uses part of it")]

/// The worked examples of [MS-OVBA] 3.2, as (section, text, container).
pub const SPEC_EXAMPLES: [(&str, &[u8], &[u8]); 3] = [
    (
        "3.2.1, No Compression Example",
        b"abcdefghijklmnopqrstuv.",
        &[
            0x01, 0x19, 0xB0, 0x00, 0x61, 0x62, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x00, 0x69,
            0x6A, 0x6B, 0x6C, 0x6D, 0x6E, 0x6F, 0x70, 0x00, 0x71, 0x72, 0x73, 0x74, 0x75, 0x76,
            0x2E,
        ],
    ),
    (
        "3.2.2, Normal Compression Example",
        b"#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa",
        &[
            0x01, 0x2F, 0xB0, 0x00, 0x23, 0x61, 0x61, 0x61, 0x62, 0x63, 0x64, 0x65, 0x82, 0x66,
            0x00, 0x70, 0x61, 0x67, 0x68, 0x69, 0x6A, 0x01, 0x38, 0x08, 0x61, 0x6B, 0x6C, 0x00,
            0x20, 0x6D, 0x6E, 0x6F, 0x70, 0x06, 0x71, 0x02, 0x70, 0x04, 0x00, 0x72, 0x73, 0x74,
            0x75, 0x76, 0x10, 0x77, 0x78, 0x79, 0x7A, 0x00, 0x2C,
        ],
    ),
    (
        "3.2.3, Maximum Compression Example (73 `a`s)",
        b"aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa",
        &[0x01, 0x03, 0xB0, 0x02, 0x61, 0x45, 0x00],
    ),
];

/// The table in [MS-OVBA] 2.4.1.3.19, transcribed: for a copy landing this
/// far into its chunk (first, last), how many of the token's 16 bits hold the
/// length, and the longest copy that length can say.
pub const SPLITS: [(usize, usize, u32, usize); 9] = [
    (1, 16, 12, 4098),
    (17, 32, 11, 2050),
    (33, 64, 10, 1026),
    (65, 128, 9, 514),
    (129, 256, 8, 258),
    (257, 512, 7, 130),
    (513, 1024, 6, 66),
    (1025, 2048, 5, 34),
    (2049, 4096, 4, 18),
];

/// A container that puts one copy token at the first and at the last
/// distance of every row of [`SPLITS`], as (distance, length bits,
/// container, decompressed). See [`chunk_with_a_copy_at`].
pub fn split_cases() -> Vec<(usize, u32, Vec<u8>, Vec<u8>)> {
    let mut cases = Vec::new();
    for (first, last, length_bits, longest) in SPLITS {
        // The chunk needs five bytes before the copy, and three bytes of room
        // after it.
        for distance in [first.max(5), last.min(4093)] {
            let (container, decompressed) = chunk_with_a_copy_at(distance, length_bits, longest);
            cases.push((distance, length_bits, container, decompressed));
        }
    }
    cases
}

/// One compressed chunk, written out by hand, that puts a copy token exactly
/// `distance` bytes into the chunk, split as `length_bits` says, and copies
/// from the chunk's first byte for as long as the token, or the chunk, has
/// room.
///
/// The chunk is `X`, then `a`, then one copy of the `a` (offset 1) long
/// enough to reach `distance`, then the copy under test, with offset
/// `distance`. Only the first byte is an `X`, so an offset read wrongly
/// shows; and it is the only match the spec's matcher can find, so this is
/// also exactly what the spec's compressor writes for the decompressed bytes.
/// Returns the container and what it decompresses to.
fn chunk_with_a_copy_at(distance: usize, length_bits: u32, longest: usize) -> (Vec<u8>, Vec<u8>) {
    let run = distance - 2;
    let length = longest.min(4096 - distance);
    let run_token = (run - 3) as u16; // offset 1, at distance 2: 12 length bits
    let copy_token = (((distance - 1) as u16) << length_bits) | (length - 3) as u16;

    let mut data = vec![0b0000_1100, b'X', b'a'];
    data.extend(run_token.to_le_bytes());
    data.extend(copy_token.to_le_bytes());
    let header = 0xB000 | (data.len() + 2 - 3) as u16;
    let mut container = vec![0x01];
    container.extend(header.to_le_bytes());
    container.extend(data);

    let mut decompressed = vec![b'X'];
    decompressed.resize(distance, b'a');
    for k in 0..length {
        decompressed.push(decompressed[k]);
    }
    (container, decompressed)
}

/// The header of a raw chunk: size 4095 (4098 bytes less three), signature
/// 0b011, flag 0.
pub const RAW_HEADER: [u8; 2] = [0xFF, 0x3F];
