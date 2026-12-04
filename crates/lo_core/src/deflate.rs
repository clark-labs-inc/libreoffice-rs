//! High-speed pure-Rust DEFLATE (RFC 1951) and zlib (RFC 1950) decompressor.
//!
//! Uses a 64-bit bit buffer with 4-byte refills and two-level flat lookup
//! tables (`FAST_BITS = 9`) so every 1..=15-bit Huffman symbol decodes in O(1)
//! without heap lookups or bit-by-bit loops.

use std::sync::OnceLock;

use crate::{LoError, Result};

const FAST_BITS: u8 = 9;
const FAST_SIZE: usize = 1 << FAST_BITS;
const FAST_MASK: usize = FAST_SIZE - 1;
const SECONDARY_FLAG: u32 = 0x8000_0000;

struct BitReader<'a> {
    data: &'a [u8],
    pos: usize,
    buf: u64,
    bits: u8,
}

impl<'a> BitReader<'a> {
    #[inline]
    fn new(data: &'a [u8]) -> Self {
        Self {
            data,
            pos: 0,
            buf: 0,
            bits: 0,
        }
    }

    #[inline(always)]
    fn refill(&mut self) {
        if self.bits < 32 {
            if self.pos + 4 <= self.data.len() {
                let chunk = u32::from_le_bytes([
                    self.data[self.pos],
                    self.data[self.pos + 1],
                    self.data[self.pos + 2],
                    self.data[self.pos + 3],
                ]) as u64;
                self.buf |= chunk << self.bits;
                self.pos += 4;
                self.bits += 32;
            } else {
                while self.bits <= 56 && self.pos < self.data.len() {
                    self.buf |= (self.data[self.pos] as u64) << self.bits;
                    self.pos += 1;
                    self.bits += 8;
                }
            }
        }
    }

    #[inline(always)]
    fn read_bits(&mut self, count: u8) -> Result<u32> {
        if count == 0 {
            return Ok(0);
        }
        if self.bits < count {
            self.refill();
            if self.bits < count {
                return Err(LoError::Parse("unexpected end of deflate stream".to_string()));
            }
        }
        let mask = (1u64 << count) - 1;
        let out = (self.buf & mask) as u32;
        self.buf >>= count;
        self.bits -= count;
        Ok(out)
    }

    #[inline]
    fn align_byte(&mut self) {
        let discard = self.bits & 7;
        self.buf >>= discard;
        self.bits -= discard;
    }

    fn read_aligned_bytes(&mut self, len: usize) -> Result<&'a [u8]> {
        self.align_byte();
        let buffered_bytes = (self.bits >> 3) as usize;
        self.pos -= buffered_bytes;
        self.buf = 0;
        self.bits = 0;
        let end = self
            .pos
            .checked_add(len)
            .ok_or_else(|| LoError::Parse("deflate block length overflow".to_string()))?;
        let slice = self
            .data
            .get(self.pos..end)
            .ok_or_else(|| LoError::Parse("unexpected end of aligned deflate block".to_string()))?;
        self.pos = end;
        Ok(slice)
    }
}

#[derive(Clone, Debug)]
struct Huffman {
    /// Entry layout:
    /// - `0`: invalid code
    /// - bit 31 == 0: `(len << 16) | symbol` for `len <= FAST_BITS`
    /// - bit 31 == 1: `SECONDARY_FLAG | (sub_bits << 24) | sub_offset`
    fast: [u32; FAST_SIZE],
    /// Secondary entries for `len > FAST_BITS`: `(total_len << 16) | symbol`.
    secondary: Vec<u32>,
}

impl Huffman {
    fn from_code_lengths(lengths: &[u8]) -> Result<Self> {
        let max_len = *lengths.iter().max().unwrap_or(&0);
        if max_len == 0 || max_len > 15 {
            return Err(LoError::Parse("invalid huffman table".to_string()));
        }

        let mut bl_count = [0u16; 16];
        for &len in lengths {
            if len > 0 {
                bl_count[len as usize] += 1;
            }
        }
        let mut next_code = [0u16; 16];
        let mut code = 0u16;
        for bits in 1..=max_len as usize {
            code = (code + bl_count[bits - 1]) << 1;
            next_code[bits] = code;
        }

        let mut fast = [0u32; FAST_SIZE];
        // Track max code length for each 9-bit prefix that overflows FAST_BITS.
        let mut prefix_max_len = [0u8; FAST_SIZE];
        let mut long_codes: Vec<(u16, u8, u16)> = Vec::new();

        for (symbol, &len) in lengths.iter().enumerate() {
            if len == 0 {
                continue;
            }
            let canonical = next_code[len as usize];
            next_code[len as usize] = canonical.wrapping_add(1);
            let reversed = reverse_bits(canonical, len);
            if len <= FAST_BITS {
                let entry = ((len as u32) << 16) | (symbol as u32);
                let step = 1usize << len;
                let mut idx = reversed as usize;
                while idx < FAST_SIZE {
                    fast[idx] = entry;
                    idx += step;
                }
            } else {
                let prefix = (reversed as usize) & FAST_MASK;
                if len > prefix_max_len[prefix] {
                    prefix_max_len[prefix] = len;
                }
                long_codes.push((reversed, len, symbol as u16));
            }
        }

        let mut secondary = Vec::new();
        if !long_codes.is_empty() {
            for (prefix, &max_sub) in prefix_max_len.iter().enumerate() {
                if max_sub > FAST_BITS {
                    let sub_bits = max_sub - FAST_BITS;
                    let offset = secondary.len();
                    secondary.resize(offset + (1usize << sub_bits), 0);
                    fast[prefix] = SECONDARY_FLAG | ((sub_bits as u32) << 24) | (offset as u32);
                }
            }
            for (reversed, len, symbol) in long_codes {
                let prefix = (reversed as usize) & FAST_MASK;
                let header = fast[prefix];
                let sub_bits = ((header >> 24) & 0x7F) as u8;
                let offset = (header & 0x00FF_FFFF) as usize;
                let sub_len = len - FAST_BITS;
                let sub_size = 1usize << sub_bits;
                let step = 1usize << sub_len;
                let entry = ((len as u32) << 16) | (symbol as u32);
                let mut idx = (reversed >> FAST_BITS) as usize;
                while idx < sub_size {
                    secondary[offset + idx] = entry;
                    idx += step;
                }
            }
        }

        Ok(Self { fast, secondary })
    }

    #[inline(always)]
    fn decode_symbol(&self, bits: &mut BitReader<'_>) -> Result<u16> {
        bits.refill();
        let entry = self.fast[(bits.buf as usize) & FAST_MASK];
        if entry == 0 {
            return Err(LoError::Parse("invalid huffman code".to_string()));
        }
        if (entry & SECONDARY_FLAG) == 0 {
            let len = (entry >> 16) as u8;
            if bits.bits < len {
                return Err(LoError::Parse("unexpected end of deflate stream".to_string()));
            }
            bits.buf >>= len;
            bits.bits -= len;
            return Ok((entry & 0xFFFF) as u16);
        }
        let sub_bits = ((entry >> 24) & 0x7F) as u8;
        let offset = (entry & 0x00FF_FFFF) as usize;
        let sub_mask = (1usize << sub_bits) - 1;
        let sub_idx = ((bits.buf >> FAST_BITS) as usize) & sub_mask;
        let sub_entry = self.secondary[offset + sub_idx];
        if sub_entry == 0 {
            return Err(LoError::Parse("invalid huffman code".to_string()));
        }
        let len = (sub_entry >> 16) as u8;
        if bits.bits < len {
            return Err(LoError::Parse("unexpected end of deflate stream".to_string()));
        }
        bits.buf >>= len;
        bits.bits -= len;
        Ok((sub_entry & 0xFFFF) as u16)
    }
}

#[inline(always)]
fn reverse_bits(code: u16, len: u8) -> u16 {
    code.reverse_bits() >> (16 - len)
}

fn fixed_literal_huffman() -> &'static Huffman {
    static FIXED_LIT: OnceLock<Huffman> = OnceLock::new();
    FIXED_LIT.get_or_init(|| {
        let mut lengths = [0u8; 288];
        for s in 0..=143 {
            lengths[s] = 8;
        }
        for s in 144..=255 {
            lengths[s] = 9;
        }
        for s in 256..=279 {
            lengths[s] = 7;
        }
        for s in 280..=287 {
            lengths[s] = 8;
        }
        Huffman::from_code_lengths(&lengths).expect("fixed literal huffman")
    })
}

fn fixed_distance_huffman() -> &'static Huffman {
    static FIXED_DIST: OnceLock<Huffman> = OnceLock::new();
    FIXED_DIST.get_or_init(|| {
        Huffman::from_code_lengths(&[5u8; 32]).expect("fixed distance huffman")
    })
}

/// Maximum allowed output size from a single DEFLATE stream (256 MiB) to
/// prevent malformed headers or zip bombs from triggering native OOM aborts.
const MAX_DEFLATE_OUTPUT: usize = 256 * 1024 * 1024;
/// Maximum initial preallocation from untrusted `expected_len` hints (4 MiB).
const MAX_PREALLOC_HINT: usize = 4 * 1024 * 1024;

/// Decompress a raw RFC 1951 DEFLATE byte stream.
pub fn inflate_raw_deflate(data: &[u8], expected_len: usize) -> Result<Vec<u8>> {
    let mut reader = BitReader::new(data);
    let mut out = Vec::with_capacity(expected_len.clamp(256, MAX_PREALLOC_HINT));
    loop {
        let is_final = reader.read_bits(1)? != 0;
        let block_type = reader.read_bits(2)? as u8;
        match block_type {
            0 => read_stored_block(&mut reader, &mut out)?,
            1 => {
                read_huffman_block(
                    &mut reader,
                    fixed_literal_huffman(),
                    fixed_distance_huffman(),
                    &mut out,
                )?;
            }
            2 => {
                let (litlen, dist) = read_dynamic_huffman_tables(&mut reader)?;
                read_huffman_block(&mut reader, &litlen, &dist, &mut out)?;
            }
            3 => return Err(LoError::Parse("reserved deflate block type".to_string())),
            _ => unreachable!(),
        }
        if out.len() > MAX_DEFLATE_OUTPUT {
            return Err(LoError::InvalidInput(
                "deflate stream exceeds maximum output size".to_string(),
            ));
        }
        if is_final {
            break;
        }
    }
    Ok(out)
}

/// Decompress a zlib-wrapped (RFC 1950) stream, falling back to raw DEFLATE if
/// no valid zlib header is present.
pub fn decode_flate_stream(data: &[u8]) -> Result<Vec<u8>> {
    if data.len() >= 2 {
        let cmf = data[0];
        let flg = data[1];
        if (cmf & 0x0F) == 8 && (((cmf as u16) << 8) | flg as u16) % 31 == 0 {
            if data.len() < 6 {
                return Err(LoError::Parse("truncated zlib stream".to_string()));
            }
            let start = 2 + if flg & 0x20 != 0 { 4 } else { 0 };
            if start > data.len().saturating_sub(4) {
                return Err(LoError::Parse("invalid zlib stream".to_string()));
            }
            return inflate_raw_deflate(&data[start..data.len() - 4], 0);
        }
    }
    inflate_raw_deflate(data, 0)
}

fn read_stored_block(reader: &mut BitReader<'_>, out: &mut Vec<u8>) -> Result<()> {
    let header = reader.read_aligned_bytes(4)?;
    let len = u16::from_le_bytes([header[0], header[1]]);
    let nlen = u16::from_le_bytes([header[2], header[3]]);
    if len != !nlen {
        return Err(LoError::Parse(
            "stored deflate block length checksum mismatch".to_string(),
        ));
    }
    let bytes = reader.read_aligned_bytes(len as usize)?;
    out.extend_from_slice(bytes);
    Ok(())
}

fn read_dynamic_huffman_tables(reader: &mut BitReader<'_>) -> Result<(Huffman, Huffman)> {
    let hlit = reader.read_bits(5)? as usize + 257;
    let hdist = reader.read_bits(5)? as usize + 1;
    let hclen = reader.read_bits(4)? as usize + 4;

    const ORDER: [usize; 19] = [
        16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15,
    ];
    let mut code_lengths = [0u8; 19];
    for i in 0..hclen {
        code_lengths[ORDER[i]] = reader.read_bits(3)? as u8;
    }
    let code_length_huffman = Huffman::from_code_lengths(&code_lengths)?;

    let total = hlit + hdist;
    let mut lengths = Vec::with_capacity(total);
    while lengths.len() < total {
        match code_length_huffman.decode_symbol(reader)? {
            symbol @ 0..=15 => lengths.push(symbol as u8),
            16 => {
                let repeat = reader.read_bits(2)? as usize + 3;
                let previous = *lengths.last().ok_or_else(|| {
                    LoError::Parse("repeat code without previous code length".to_string())
                })?;
                lengths.resize(lengths.len() + repeat, previous);
            }
            17 => {
                let repeat = reader.read_bits(3)? as usize + 3;
                lengths.resize(lengths.len() + repeat, 0);
            }
            18 => {
                let repeat = reader.read_bits(7)? as usize + 11;
                lengths.resize(lengths.len() + repeat, 0);
            }
            other => {
                return Err(LoError::Parse(format!(
                    "invalid code length symbol {other}"
                )))
            }
        }
    }
    if lengths.len() > total {
        lengths.truncate(total);
    }

    let litlen = Huffman::from_code_lengths(&lengths[..hlit])?;
    let dist_lengths = &lengths[hlit..hlit + hdist];
    let dist = if dist_lengths.iter().all(|&len| len == 0) {
        Huffman::from_code_lengths(&[1])?
    } else {
        Huffman::from_code_lengths(dist_lengths)?
    };
    Ok((litlen, dist))
}

fn read_huffman_block(
    reader: &mut BitReader<'_>,
    litlen: &Huffman,
    dist: &Huffman,
    out: &mut Vec<u8>,
) -> Result<()> {
    const LEN_BASES: [usize; 29] = [
        3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115,
        131, 163, 195, 227, 258,
    ];
    const LEN_EXTRA: [u8; 29] = [
        0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
    ];
    const DIST_BASES: [usize; 30] = [
        1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537,
        2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
    ];
    const DIST_EXTRA: [u8; 30] = [
        0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12,
        13, 13,
    ];

    loop {
        let symbol = litlen.decode_symbol(reader)?;
        if symbol < 256 {
            out.push(symbol as u8);
            continue;
        }
        if symbol == 256 {
            return Ok(());
        }
        if symbol > 285 {
            return Err(LoError::Parse(format!(
                "invalid deflate literal/length symbol {symbol}"
            )));
        }
        let len_idx = (symbol - 257) as usize;
        let extra_len = LEN_EXTRA[len_idx];
        let length = LEN_BASES[len_idx]
            + if extra_len == 0 {
                0
            } else {
                reader.read_bits(extra_len)? as usize
            };

        let dist_sym = dist.decode_symbol(reader)? as usize;
        if dist_sym >= DIST_BASES.len() {
            return Err(LoError::Parse(format!(
                "invalid deflate distance symbol {dist_sym}"
            )));
        }
        let extra_dist = DIST_EXTRA[dist_sym];
        let distance = DIST_BASES[dist_sym]
            + if extra_dist == 0 {
                0
            } else {
                reader.read_bits(extra_dist)? as usize
            };
        if distance == 0 || distance > out.len() {
            return Err(LoError::Parse(
                "invalid deflate back-reference distance".to_string(),
            ));
        }

        let start = out.len() - distance;
        if distance >= length {
            out.extend_from_within(start..start + length);
        } else if distance == 1 {
            let byte = out[start];
            out.resize(out.len() + length, byte);
        } else {
            let mut remaining = length;
            while remaining > 0 {
                let chunk = remaining.min(out.len() - start);
                out.extend_from_within(start..start + chunk);
                remaining -= chunk;
            }
        }
    }
}

/// Fast Adler-32 checksum using chunked modulo deferral (NMAX = 5552).
pub fn adler32(bytes: &[u8]) -> u32 {
    const MOD: u32 = 65_521;
    const NMAX: usize = 5_552;
    let mut a = 1u32;
    let mut b = 0u32;
    for chunk in bytes.chunks(NMAX) {
        for &byte in chunk {
            a += byte as u32;
            b += a;
        }
        a %= MOD;
        b %= MOD;
    }
    (b << 16) | a
}

struct DeflateBitWriter {
    out: Vec<u8>,
    buf: u64,
    bits: u8,
}

impl DeflateBitWriter {
    fn new(capacity: usize) -> Self {
        Self {
            out: Vec::with_capacity(capacity),
            buf: 0,
            bits: 0,
        }
    }

    #[inline(always)]
    fn write_bits(&mut self, value: u32, count: u8) {
        self.buf |= (value as u64) << self.bits;
        self.bits += count;
        while self.bits >= 8 {
            self.out.push((self.buf & 0xFF) as u8);
            self.buf >>= 8;
            self.bits -= 8;
        }
    }

    #[inline(always)]
    fn write_fixed_lit(&mut self, sym: u16) {
        let (code, len) = match sym {
            0..=143 => (reverse_bits(0x0030 + sym, 8), 8),
            144..=255 => (reverse_bits(0x0190 + (sym - 144), 9), 9),
            256..=279 => (reverse_bits(sym - 256, 7), 7),
            280..=287 => (reverse_bits(0x00C0 + (sym - 280), 8), 8),
            _ => unreachable!(),
        };
        self.write_bits(code as u32, len);
    }

    #[inline(always)]
    fn write_match(&mut self, length: usize, distance: usize) {
        const LEN_BASES: [usize; 29] = [
            3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99,
            115, 131, 163, 195, 227, 258,
        ];
        const LEN_EXTRA: [u8; 29] = [
            0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
        ];
        const DIST_BASES: [usize; 30] = [
            1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025,
            1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
        ];
        const DIST_EXTRA: [u8; 30] = [
            0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12,
            12, 13, 13,
        ];

        let len_idx = if length == 258 {
            28
        } else {
            let mut idx = 0usize;
            while idx + 1 < 28 && LEN_BASES[idx + 1] <= length {
                idx += 1;
            }
            idx
        };
        self.write_fixed_lit(257 + len_idx as u16);
        let l_extra = LEN_EXTRA[len_idx];
        if l_extra > 0 {
            self.write_bits((length - LEN_BASES[len_idx]) as u32, l_extra);
        }

        let mut dist_idx = 0usize;
        while dist_idx + 1 < DIST_BASES.len() && DIST_BASES[dist_idx + 1] <= distance {
            dist_idx += 1;
        }
        let dist_code = reverse_bits(dist_idx as u16, 5);
        self.write_bits(dist_code as u32, 5);
        let d_extra = DIST_EXTRA[dist_idx];
        if d_extra > 0 {
            self.write_bits((distance - DIST_BASES[dist_idx]) as u32, d_extra);
        }
    }

    fn finish(mut self) -> Vec<u8> {
        if self.bits > 0 {
            self.out.push((self.buf & 0xFF) as u8);
            self.buf = 0;
            self.bits = 0;
        }
        self.out
    }
}

/// Fast pure-Rust zlib (RFC 1950 + fixed-Huffman LZ77) compressor.
///
/// Optimized for document/image scanlines and PDF streams: uses a 4K-entry
/// hash table plus fast distance-1/distance-4 run detection for 20×–150×
/// compression on typical rasterized pages at hundreds of MB/s.
pub fn compress_zlib_fast(input: &[u8]) -> Vec<u8> {
    let mut writer = DeflateBitWriter::new((input.len() / 8).max(64));
    // Zlib header: CMF=0x78 (deflate, 32K window), FLG=0x01 (no dict, fastest).
    writer.out.push(0x78);
    writer.out.push(0x01);
    // Final fixed-Huffman block: BFINAL=1, BTYPE=01 -> 0b011.
    writer.write_bits(0b011, 3);

    const HASH_BITS: usize = 12;
    const HASH_SIZE: usize = 1 << HASH_BITS;
    const HASH_MASK: usize = HASH_SIZE - 1;
    const MAX_DIST: usize = 32_768;
    const MAX_MATCH: usize = 258;

    let mut head = vec![u32::MAX; HASH_SIZE];
    let len = input.len();
    let mut pos = 0usize;

    while pos < len {
        let mut best_len = 0usize;
        let mut best_dist = 0usize;

        if pos + 4 <= len {
            let max_len = (len - pos).min(MAX_MATCH);

            // Fast check for distance-1 (byte RLE) and distance-4 (RGBA pixel RLE).
            for d in [1usize, 4usize] {
                if pos >= d && input[pos] == input[pos - d] {
                    let mut m = 0usize;
                    while m < max_len && input[pos + m] == input[pos - d + m] {
                        m += 1;
                    }
                    if m > best_len {
                        best_len = m;
                        best_dist = d;
                        if best_len == max_len {
                            break;
                        }
                    }
                }
            }

            let v = u32::from_le_bytes([
                input[pos],
                input[pos + 1],
                input[pos + 2],
                input[pos + 3],
            ]);
            let h = ((v.wrapping_mul(0x1E35_A7BD)) >> (32 - HASH_BITS)) as usize & HASH_MASK;
            let prev = head[h];
            head[h] = pos as u32;

            if best_len < max_len && prev != u32::MAX {
                let prev_pos = prev as usize;
                let dist = pos - prev_pos;
                if dist > 0 && dist <= MAX_DIST && input[prev_pos..prev_pos + 4] == input[pos..pos + 4] {
                    let mut m = 4usize;
                    while m < max_len && input[prev_pos + m] == input[pos + m] {
                        m += 1;
                    }
                    if m > best_len {
                        best_len = m;
                        best_dist = dist;
                    }
                }
            }
        }

        if best_len >= 3 {
            writer.write_match(best_len, best_dist);
            // Update hash for the next position inside short matches to catch nearby repeats.
            if pos + 5 <= len && best_len < 32 {
                let next_p = pos + 1;
                let v = u32::from_le_bytes([
                    input[next_p],
                    input[next_p + 1],
                    input[next_p + 2],
                    input[next_p + 3],
                ]);
                let h = ((v.wrapping_mul(0x1E35_A7BD)) >> (32 - HASH_BITS)) as usize & HASH_MASK;
                head[h] = next_p as u32;
            }
            pos += best_len;
        } else {
            writer.write_fixed_lit(input[pos] as u16);
            pos += 1;
        }
    }

    // End-of-block symbol 256.
    writer.write_fixed_lit(256);
    let mut out = writer.finish();
    out.extend_from_slice(&adler32(input).to_be_bytes());
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fast_zlib_round_trips_mixed_and_repetitive_payloads() {
        let mut payload = Vec::new();
        payload.extend_from_slice(&[255u8; 4096]);
        payload.extend_from_slice(b"Hello libreoffice-rs compressed PNG and PDF stream! ");
        for i in 0..200u16 {
            payload.extend_from_slice(&[
                (i & 0xFF) as u8,
                ((i * 7) & 0xFF) as u8,
                255,
                255,
            ]);
        }
        payload.extend_from_slice(&[0u8; 8192]);
        let compressed = compress_zlib_fast(&payload);
        assert!(
            compressed.len() < payload.len() / 10,
            "expected >10x compression: {} -> {}",
            payload.len(),
            compressed.len()
        );
        let decoded = decode_flate_stream(&compressed).expect("inflate fast zlib");
        assert_eq!(decoded, payload);
    }
}
