//! [MS-OVBA] 2.4.1 compression, the run-length scheme every compressed part
//! of a VBA project uses: the `dir` stream, and each module's source.
//!
//! A CompressedContainer is the signature byte 0x01, then chunks. Each chunk
//! holds at most 4096 decompressed bytes behind a 2-byte header (its size
//! less three, the signature 0b011, and a flag saying whether it is
//! compressed). A compressed chunk is groups of up to eight tokens, each
//! group led by a flag byte whose bits, lowest first, say whether a token is
//! a literal byte or a 2-byte copy token. How a copy token's 16 bits divide
//! between offset and length depends on how far into its chunk the copy
//! lands: the table in 2.4.1.3.19. A raw chunk is 4096 bytes stored as they
//! are, padded with zeros if the data ran out, and the padding comes back on
//! decompression: a caller that knows the true length trims to it.
//!
//! [`decompress`] follows the spec's pseudocode, including its tolerance of a
//! last chunk that the container cuts short. It refuses, as
//! [`ErrorCode::Unreadable`](crate::ErrorCode::Unreadable), wherever going on
//! would mean reading past the container, copying from outside the chunk,
//! or growing a chunk past 4096 bytes, and a chunk whose signature is not
//! 0b011. It never panics on what it is handed.
//!
//! The compressor is the spec's pseudocode too, and it is crate-private until
//! Excel has been seen to accept what it writes. It round-trips, but it does
//! not reproduce the bytes Excel writes, which are larger: so a stream that
//! is not being changed must never be recompressed.

use std::fmt::Display;

use crate::error::{Error, Result};

/// The SignatureByte that opens every CompressedContainer.
const SIGNATURE: u8 = 0x01;

/// The most bytes a chunk decompresses to, and the size of a raw chunk's data.
const CHUNK: usize = 4096;

/// A chunk header's 3-bit CompressedChunkSignature, in place.
const CHUNK_SIGNATURE: u16 = 0b011 << 12;

/// A chunk header's CompressedChunkFlag: set when the chunk is compressed.
const COMPRESSED: u16 = 0x8000;

/// Decompress a CompressedContainer ([MS-OVBA] 2.4.1.3.1).
///
/// A raw last chunk comes back with the zeros that pad it to 4096 bytes.
///
/// # Errors
///
/// [`ErrorCode::Unreadable`](crate::ErrorCode::Unreadable) when the bytes are
/// not a well-formed container, with the byte offset where reading failed.
pub fn decompress(container: &[u8]) -> Result<Vec<u8>> {
    match container.first() {
        Some(&SIGNATURE) => {}
        Some(other) => {
            return Err(corrupt(
                0,
                format_args!("the signature byte is {other:#04x}, not 0x01"),
            ));
        }
        None => return Err(corrupt(0, "it is empty, with no signature byte")),
    }
    let mut out = Vec::with_capacity(container.len() * 2);
    let mut current = 1;
    while current < container.len() {
        current = decompress_chunk(container, current, &mut out)?;
    }
    Ok(out)
}

/// Decompress the chunk that starts at `chunk_start` onto `out`
/// ([MS-OVBA] 2.4.1.3.2), returning where the next chunk starts.
fn decompress_chunk(container: &[u8], chunk_start: usize, out: &mut Vec<u8>) -> Result<usize> {
    let header = read_u16(container, chunk_start, container.len())
        .ok_or_else(|| corrupt(chunk_start, "the chunk header is cut short"))?;
    if header & 0x7000 != CHUNK_SIGNATURE {
        return Err(corrupt(
            chunk_start,
            format_args!(
                "the chunk signature is {:#05b}, not 0b011",
                (header >> 12) & 0b111
            ),
        ));
    }
    let size = usize::from(header & 0x0FFF) + 3;
    let data = chunk_start + 2;

    if header & COMPRESSED == 0 {
        let raw = container
            .get(data..data + CHUNK)
            .ok_or_else(|| corrupt(data, "the raw chunk is shorter than 4096 bytes"))?;
        out.extend_from_slice(raw);
        return Ok(data + CHUNK);
    }

    let end = container.len().min(chunk_start + size);
    let decompressed_start = out.len();
    let mut current = data;
    while current < end {
        let flags = container[current];
        current += 1;
        for index in 0..8 {
            if current >= end {
                break;
            }
            if flags >> index & 1 == 0 {
                out.push(container[current]);
                current += 1;
            } else {
                let token = read_u16(container, current, end)
                    .ok_or_else(|| corrupt(current, "the copy token is cut short"))?;
                let difference = out.len() - decompressed_start;
                let (offset, length) = unpack_copy_token(token, difference);
                if offset > difference {
                    return Err(corrupt(
                        current,
                        format_args!(
                            "the copy token reaches back {offset} from position \
                             {difference} of its chunk"
                        ),
                    ));
                }
                let source = out.len() - offset;
                for i in 0..length {
                    out.push(out[source + i]);
                }
                current += 2;
            }
            if out.len() - decompressed_start > CHUNK {
                return Err(corrupt(current, "the chunk decompresses past 4096 bytes"));
            }
        }
    }
    Ok(current)
}

/// The little-endian u16 at `at`, if it lies wholly before `end`.
fn read_u16(bytes: &[u8], at: usize, end: usize) -> Option<u16> {
    match bytes.get(at..at.checked_add(2)?.min(end))? {
        &[low, high] => Some(u16::from_le_bytes([low, high])),
        _ => None,
    }
}

fn corrupt(at: usize, what: impl Display) -> Error {
    Error::unreadable(format!(
        "the compressed data is corrupt at byte {at}: {what}"
    ))
}

/// The number of bits a copy token spends on its offset, from how far into
/// its chunk the copy lands: CopyToken Help ([MS-OVBA] 2.4.1.3.19.1), the
/// ceiling of the base-2 logarithm of that distance, and at least four.
fn bit_count(difference: usize) -> u32 {
    let ceil_log2 = match difference {
        0 | 1 => 0,
        d => (d - 1).ilog2() + 1,
    };
    ceil_log2.max(4)
}

/// Unpack CopyToken ([MS-OVBA] 2.4.1.3.19.2): the offset back from the
/// current position, and the number of bytes to copy.
fn unpack_copy_token(token: u16, difference: usize) -> (usize, usize) {
    let bits = bit_count(difference);
    let length_mask = 0xFFFF_u16 >> bits;
    let length = usize::from(token & length_mask) + 3;
    let offset = usize::from(token >> (16 - bits)) + 1;
    (offset, length)
}

/// Compress `data` into a CompressedContainer, by the spec's pseudocode
/// ([MS-OVBA] 2.4.1.3.6).
#[cfg_attr(
    not(test),
    expect(
        dead_code,
        reason = "the fixture builder and the write path will call it"
    )
)]
pub(crate) fn compress(data: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(1 + data.len() + data.len() / 8 + 2);
    out.push(SIGNATURE);
    for chunk in data.chunks(CHUNK) {
        compress_chunk(chunk, &mut out);
    }
    out
}

/// Compressing a DecompressedChunk ([MS-OVBA] 2.4.1.3.7): append one chunk,
/// compressed if the compressed form fits in 4096 bytes of data, and raw,
/// padded to 4096 bytes, if it does not.
fn compress_chunk(chunk: &[u8], out: &mut Vec<u8>) {
    let chunk_start = out.len();
    let end = chunk_start + 2 + CHUNK;
    out.extend([0, 0]);

    // The spec's CompressedCurrent is `out.len()`, except that where a token
    // will not fit it jumps to the end of the chunk; `full` stands for that.
    let mut current = 0;
    let mut full = false;
    while current < chunk.len() && !full && out.len() < end {
        // Compressing a TokenSequence (2.4.1.3.8).
        let flag_index = out.len();
        out.push(0);
        let mut flags = 0u8;
        for index in 0..8 {
            if current >= chunk.len() || full || out.len() >= end {
                break;
            }
            // Compressing a Token (2.4.1.3.9).
            match matching(chunk, current) {
                Some((offset, length)) if out.len() + 1 < end => {
                    out.extend(pack_copy_token(offset, length, current).to_le_bytes());
                    flags |= 1 << index;
                    current += length;
                }
                Some(_) => full = true,
                None => {
                    out.push(chunk[current]);
                    current += 1;
                }
            }
        }
        out[flag_index] = flags;
    }

    let compressed = current == chunk.len();
    if !compressed {
        // Compressing a RawChunk (2.4.1.3.10).
        out.truncate(chunk_start + 2);
        out.extend_from_slice(chunk);
        out.resize(end, 0);
    }
    let size = (out.len() - chunk_start - 3) as u16;
    let flag = if compressed { COMPRESSED } else { 0 };
    let header = size | CHUNK_SIGNATURE | flag;
    out[chunk_start..chunk_start + 2].copy_from_slice(&header.to_le_bytes());
}

/// Matching ([MS-OVBA] 2.4.1.3.19.4): the offset and length of the longest
/// earlier match in the chunk for the bytes at `current`, the closest on a
/// tie, if it is at least three bytes long.
///
/// The search is the spec's, exhaustive and backwards from the closest
/// candidate, with two shortcuts that cannot change its answer: a candidate
/// is only measured if it agrees with `current` at the one byte where it
/// would have to beat the best so far, and the search stops once a match
/// runs to the end of the chunk, which nothing farther back can then beat.
fn matching(chunk: &[u8], current: usize) -> Option<(usize, usize)> {
    let remaining = chunk.len() - current;
    let mut best_length = 0;
    let mut best_candidate = 0;
    for candidate in (0..current).rev() {
        if best_length == remaining {
            break;
        }
        if chunk[candidate + best_length] != chunk[current + best_length] {
            continue;
        }
        let mut length = 0;
        while length < remaining && chunk[candidate + length] == chunk[current + length] {
            length += 1;
        }
        if length > best_length {
            best_length = length;
            best_candidate = candidate;
        }
    }
    if best_length < 3 {
        return None;
    }
    let maximum_length = (0xFFFF_usize >> bit_count(current)) + 3;
    Some((current - best_candidate, best_length.min(maximum_length)))
}

/// Pack CopyToken ([MS-OVBA] 2.4.1.3.19.3).
fn pack_copy_token(offset: usize, length: usize, difference: usize) -> u16 {
    let bits = bit_count(difference);
    (((offset - 1) << (16 - bits)) | (length - 3)) as u16
}

#[cfg(test)]
#[path = "../tests/support/compression.rs"]
mod vectors;

#[cfg(test)]
mod tests {
    use super::vectors::{RAW_HEADER, SPEC_EXAMPLES, split_cases};
    use super::{compress, decompress};

    #[test]
    fn the_spec_examples_compress_to_the_spec_bytes() {
        for (section, text, container) in SPEC_EXAMPLES {
            assert_eq!(compress(text), container, "{section}");
        }
    }

    #[test]
    fn a_copy_at_either_end_of_every_row_of_the_split_table_packs_as_the_table_says() {
        for (distance, length_bits, container, decompressed) in split_cases() {
            assert_eq!(
                compress(&decompressed),
                container,
                "a copy {distance} bytes into its chunk, with {length_bits} length bits"
            );
        }
    }

    fn round_trip(data: &[u8]) -> Vec<u8> {
        decompress(&compress(data)).expect("the compressor writes a well-formed container")
    }

    /// Module source, invented for the test, that repeats as source does.
    fn source(bytes: usize) -> Vec<u8> {
        let mut text = Vec::new();
        let mut n = 0;
        while text.len() < bytes {
            text.extend(
                format!(
                    "Public Sub Step{n}(ByVal count As Long)\r\n    \
                     Dim i As Long\r\n    For i = 1 To count * {n}\r\n        \
                     Debug.Print \"step {n}\", i\r\n    Next i\r\nEnd Sub\r\n\r\n"
                )
                .bytes(),
            );
            n += 1;
        }
        text.truncate(bytes);
        text
    }

    /// Bytes from a fixed xorshift, drawn from an alphabet of `symbols`: with
    /// 256 they hardly compress; with few they compress well.
    fn noise(bytes: usize, symbols: u32, seed: u64) -> Vec<u8> {
        let mut state = seed | 1;
        (0..bytes)
            .map(|_| {
                state ^= state << 13;
                state ^= state >> 7;
                state ^= state << 17;
                (state % u64::from(symbols)) as u8
            })
            .collect()
    }

    #[test]
    fn empty_input_is_the_signature_byte_alone_and_comes_back_empty() {
        assert_eq!(compress(b""), [0x01]);
        assert_eq!(round_trip(b""), b"");
    }

    #[test]
    fn one_chunk_of_source_round_trips_and_shrinks() {
        let text = source(1500);
        let container = compress(&text);
        assert!(
            container.len() < text.len() / 2,
            "{} bytes",
            container.len()
        );
        assert_eq!(round_trip(&text), text);
    }

    #[test]
    fn source_over_several_chunks_round_trips() {
        for bytes in [4097, 8192, 8193, 20_000] {
            let text = source(bytes);
            assert_eq!(round_trip(&text), text, "{bytes} bytes");
        }
    }

    #[test]
    fn a_chunk_that_does_not_shrink_is_stored_raw_and_round_trips() {
        let noise = noise(4096, 256, 1);
        let container = compress(&noise);
        assert_eq!(container[1..3], RAW_HEADER);
        assert_eq!(container.len(), 1 + 2 + 4096);
        assert_eq!(round_trip(&noise), noise);

        // And a compressed chunk after it still counts from its own start.
        let mut both = noise;
        both.extend(source(3000));
        assert_eq!(round_trip(&both), both);
    }

    #[test]
    fn a_raw_last_chunk_comes_back_padded_with_zeros() {
        // 3700 bytes as literals take 3700 + 463 flag bytes: more than 4096.
        let noise = noise(3700, 256, 2);
        let mut padded = noise.clone();
        padded.resize(4096, 0);
        assert_eq!(compress(&noise)[1..3], RAW_HEADER);
        assert_eq!(round_trip(&noise), padded);
    }

    #[test]
    fn a_copy_at_either_end_of_every_row_of_the_split_table_round_trips() {
        for (distance, length_bits, _, decompressed) in split_cases() {
            assert_eq!(
                round_trip(&decompressed),
                decompressed,
                "a copy {distance} bytes into its chunk, with {length_bits} length bits"
            );
        }
    }

    #[test]
    fn any_input_comes_back_whole_save_a_raw_last_chunk_padding() {
        let lengths = [1, 2, 3, 4, 17, 4095, 4096, 4097, 8191, 8192, 8193, 12_289];
        for symbols in [1, 2, 4, 16, 256] {
            for (seed, bytes) in (1..).zip(lengths) {
                let data = noise(bytes, symbols, seed);
                let back = round_trip(&data);
                let what = format!("{bytes} bytes of {symbols} symbols");
                assert_eq!(back[..bytes], data, "{what}");
                assert!(back[bytes..].iter().all(|&b| b == 0), "{what}");
                assert_eq!(back.len().div_ceil(4096), bytes.div_ceil(4096), "{what}");
            }
        }
    }
}
