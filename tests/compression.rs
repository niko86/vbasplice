//! [MS-OVBA] 2.4.1 decompression at the library seam, held to bytes that
//! come from somewhere other than the code: the spec's worked examples and
//! chunks written out by hand (`support/compression.rs`), and corrupt
//! containers that must come back unreadable.

use vbasplice::ErrorCode;
use vbasplice::compression::decompress;

#[path = "support/compression.rs"]
mod vectors;

use vectors::{RAW_HEADER, SPEC_EXAMPLES, split_cases};

#[test]
fn the_spec_examples_decompress() {
    for (section, text, container) in SPEC_EXAMPLES {
        assert_eq!(decompress(container).unwrap(), text, "{section}");
    }
}

fn some_bytes(count: usize) -> Vec<u8> {
    (0..count).map(|i| (i % 251) as u8).collect()
}

#[test]
fn a_raw_chunk_then_a_compressed_one_decompresses_with_distances_counted_from_each_chunk() {
    let raw = some_bytes(4096);
    let mut container = vec![0x01];
    container.extend(RAW_HEADER);
    container.extend(&raw);
    // "bc", then a copy of offset 2, length 3, two bytes into the chunk: 4
    // offset bits, so the token is 1 << 12. Counted from the start of the
    // container instead, the copy would land 4098 bytes in and split 12/4.
    container.extend([0x04, 0xB0, 0b0000_0100, b'b', b'c', 0x00, 0x10]);

    let mut expected = raw;
    expected.extend(b"bcbcb");
    assert_eq!(decompress(&container).unwrap(), expected);
}

#[test]
fn a_raw_last_chunk_gives_back_its_zero_padding() {
    // [MS-OVBA] 2.4.1.3.10: a raw chunk is always 4096 bytes, padded with
    // zeros that cannot be told from data.
    let mut container = vec![0x01];
    container.extend(RAW_HEADER);
    container.extend(b"abc");
    container.resize(1 + 2 + 4096, 0);

    let mut expected = b"abc".to_vec();
    expected.resize(4096, 0);
    assert_eq!(decompress(&container).unwrap(), expected);
}

/// A raw chunk's header with `size_field` in its CompressedChunkSize: the
/// field (the chunk's size less three) in bits 0 to 11, the signature 0b011
/// in bits 12 to 14, and the flag 0 in bit 15.
fn raw_header(size_field: u16) -> [u8; 2] {
    let (signature, flag) = (0b011_u16, 0_u16);
    ((size_field & 0x0FFF) | (signature << 12) | (flag << 15)).to_le_bytes()
}

/// [MS-OVBA] 2.4.1.1.5 says a raw chunk's size MUST be 4095, but the
/// pseudocode of 2.4.1.3.2 never reads it, and nor does the reader.
#[test]
fn a_raw_chunk_is_its_4096_bytes_whatever_its_size_field_says() {
    assert_eq!(raw_header(4095), RAW_HEADER);
    assert_eq!(raw_header(0), [0x00, 0x30]);
    assert_eq!(raw_header(528), [0x10, 0x32]);

    let raw = some_bytes(4096);
    for size_field in [4095, 0, 528] {
        let mut container = vec![0x01];
        container.extend(raw_header(size_field));
        container.extend(&raw);
        assert_eq!(decompress(&container).unwrap(), raw, "size {size_field}");
    }
}

#[test]
fn the_chunk_after_a_raw_chunk_starts_4096_bytes_on_whatever_its_size_field_says() {
    let raw = some_bytes(4096);
    for size_field in [0, 528] {
        let mut container = vec![0x01];
        container.extend(raw_header(size_field));
        container.extend(&raw);
        // The compressed chunk that follows the raw one further up: "bc",
        // then a copy of offset 2, length 3.
        container.extend([0x04, 0xB0, 0b0000_0100, b'b', b'c', 0x00, 0x10]);

        let mut expected = raw.clone();
        expected.extend(b"bcbcb");
        assert_eq!(
            decompress(&container).unwrap(),
            expected,
            "size {size_field}"
        );
    }
}

#[test]
fn a_corrupt_container_is_unreadable_and_never_a_panic() {
    let truncated_raw_chunk = [0x01, 0xFF, 0x3F, b'a', b'b'];
    let cases: [(&str, &[u8]); 9] = [
        ("empty", &[]),
        (
            "a signature byte other than 0x01",
            &[0x00, 0x19, 0xB0, 0x00, b'a'],
        ),
        ("a chunk header cut short", &[0x01, 0x19]),
        // 0xA019: signature 0b010.
        (
            "a chunk signature other than 0b011",
            &[0x01, 0x19, 0xA0, 0x00, b'a'],
        ),
        ("a raw chunk cut short", &truncated_raw_chunk),
        // A copy token first in its chunk, with nothing before it to copy.
        (
            "a copy with nothing to copy from",
            &[0x01, 0x02, 0xB0, 0x01, 0x00, 0x00],
        ),
        // `a`, then offset 2 one byte into the chunk.
        (
            "a copy from before the chunk",
            &[0x01, 0x03, 0xB0, 0x02, b'a', 0x00, 0x10],
        ),
        // The chunk ends one byte into the copy token.
        (
            "a copy token cut short",
            &[0x01, 0x02, 0xB0, 0x02, b'a', 0x00],
        ),
        // `a`, a copy of 4095 bytes (offset 1), then `b`: 4097 bytes.
        (
            "a chunk longer than 4096 bytes",
            &[0x01, 0x04, 0xB0, 0x02, b'a', 0xFC, 0x0F, b'b'],
        ),
    ];
    for (what, container) in cases {
        let error = decompress(container).expect_err(what);
        assert_eq!(error.code(), ErrorCode::Unreadable, "{what}: {error}");
    }
}

#[test]
fn a_copy_token_at_either_end_of_every_row_of_the_split_table_decompresses() {
    for (distance, length_bits, container, decompressed) in split_cases() {
        assert_eq!(
            decompress(&container).unwrap(),
            decompressed,
            "a copy token {distance} bytes into its chunk, with {length_bits} length bits"
        );
    }
}
