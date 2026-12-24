//! Embedded OpenType (`.fntdata` in a PPTX, EOT on the web) to a plain
//! TrueType font, after the W3C submissions "Embedded OpenType (EOT) File
//! Format" and "MicroType Express (MTX) Font Format" (2008).
//!
//! An EOT is a little-endian header and the font data, which may be XORed
//! with 0x50 and compressed with MicroType Express. MTX is three LZCOMP
//! blocks (an LZ77 variant over three adaptive Huffman trees) holding the
//! font in Compact Table Format: the tables of the font, with `glyf` stored
//! as point triplets, `loca` left out and `cvt `, `hdmx` and `VDMX`
//! predicted. Only the first block is decoded: the other two are the
//! glyphs' hinting instructions, which a PDF does not use, so the glyphs
//! come back without instructions and `cvt `, `fpgm`, `prep`, `hdmx`,
//! `VDMX` and `DSIG` are dropped.
//!
//! Malformed data gives `None`; every size read from the file is checked
//! before it is used.

const TTEMBED_TTCOMPRESSED: u32 = 0x4;
const TTEMBED_XORENCRYPTDATA: u32 = 0x1000_0000;
const EOT_MAGIC: u16 = 0x504C;

/// The most bytes one LZCOMP block may decode to (its length field has 24
/// bits; run-length decoding can expand it further).
const MAX_BLOCK_OUTPUT: usize = 64 * 1024 * 1024;

/// The TrueType font in an EOT, decompressed when it is MicroType Express.
pub fn decode_eot(eot: &[u8]) -> Option<Vec<u8>> {
    let le32 = |at: usize| -> Option<u32> {
        Some(u32::from_le_bytes(eot.get(at..at + 4)?.try_into().ok()?))
    };
    let eot_size = le32(0)? as usize;
    let data_size = le32(4)? as usize;
    let version = le32(8)?;
    let flags = le32(12)?;
    let magic = u16::from_le_bytes(eot.get(34..36)?.try_into().ok()?);
    if magic != EOT_MAGIC || !matches!(version, 0x0001_0000 | 0x0002_0001 | 0x0002_0002) {
        return None;
    }
    // FontData closes the structure in every version.
    let end = eot_size.min(eot.len());
    let mut data = eot.get(end.checked_sub(data_size)?..end)?.to_vec();
    if flags & TTEMBED_XORENCRYPTDATA != 0 {
        data.iter_mut().for_each(|b| *b ^= 0x50);
    }
    if flags & TTEMBED_TTCOMPRESSED != 0 {
        decode_mtx(&data)
    } else {
        Some(data)
    }
}

/// A MicroType Express font: the first block, from Compact Table Format.
fn decode_mtx(mtx: &[u8]) -> Option<Vec<u8>> {
    let be24 = |at: usize| -> Option<usize> {
        let b = mtx.get(at..at + 3)?;
        Some(usize::from(b[0]) << 16 | usize::from(b[1]) << 8 | usize::from(b[2]))
    };
    let version = *mtx.first()?;
    let offset2 = be24(4)?;
    let offset3 = be24(7)?;
    if !(10 <= offset2 && offset2 <= offset3 && offset3 <= mtx.len()) {
        return None;
    }
    let ctf = lzcomp(&mtx[10..offset2], version)?;
    ctf_to_ttf(&ctf)
}

// ---------------------------------------------------------------------------
// LZCOMP

struct Bits<'a> {
    data: &'a [u8],
    next: usize,
    buffer: u16,
    left: u8,
}

impl<'a> Bits<'a> {
    fn new(data: &'a [u8]) -> Self {
        Self {
            data,
            next: 0,
            buffer: 0,
            left: 0,
        }
    }

    /// Most significant bit first.
    fn bit(&mut self) -> Option<bool> {
        if self.left == 0 {
            self.buffer = u16::from(*self.data.get(self.next)?);
            self.next += 1;
            self.left = 8;
        }
        self.left -= 1;
        self.buffer <<= 1;
        Some(self.buffer & 0x100 != 0)
    }

    fn value(&mut self, bits: u32) -> Option<u32> {
        let mut v = 0;
        for _ in 0..bits {
            v = v << 1 | u32::from(self.bit()?);
        }
        Some(v)
    }
}

#[derive(Clone, Copy)]
struct Node {
    up: usize,
    left: usize,
    right: usize,
    /// The symbol of a leaf; None for an inner node.
    code: Option<u16>,
    weight: u64,
}

/// An adaptive Huffman tree over the symbols `0..range`, kept in sibling
/// order (weights never increase with the index), as in the reference
/// `AHUFF.C`.
struct Ahuff {
    tree: Vec<Node>,
    leaf: Vec<usize>,
}

const ROOT: usize = 1;

impl Ahuff {
    fn new(range: usize) -> Self {
        let mut tree = vec![
            Node {
                up: 0,
                left: 0,
                right: 0,
                code: None,
                weight: 1,
            };
            2 * range
        ];
        // Index 0 is unused; its weight stops the sibling search.
        tree[0].weight = u64::MAX;
        for (i, node) in tree.iter_mut().enumerate().skip(2) {
            node.up = i / 2;
        }
        for (i, node) in tree.iter_mut().enumerate().take(range).skip(1) {
            node.left = 2 * i;
            node.right = 2 * i + 1;
        }
        let mut leaf = vec![0; range];
        for (i, slot) in leaf.iter_mut().enumerate() {
            tree[range + i].code = Some(i as u16);
            *slot = range + i;
        }
        for i in (ROOT..range).rev() {
            tree[i].weight = tree[2 * i].weight + tree[2 * i + 1].weight;
        }
        let mut t = Self { tree, leaf };
        if range > 256 && range < 512 {
            // The symbol tree: copy commands and the single-byte copies
            // start likelier than literals.
            t.update(t.leaf[256]);
            t.update(t.leaf[257]);
            for _ in 0..12 {
                t.update(t.leaf[range - 3]);
            }
            for _ in 0..6 {
                t.update(t.leaf[range - 2]);
            }
        } else {
            for _ in 0..2 {
                for i in 0..range {
                    t.update(t.leaf[i]);
                }
            }
        }
        t
    }

    fn swap(&mut self, a: usize, b: usize) {
        let (up_a, up_b) = (self.tree[a].up, self.tree[b].up);
        self.tree.swap(a, b);
        self.tree[a].up = up_a;
        self.tree[b].up = up_b;
        for at in [a, b] {
            let node = self.tree[at];
            match node.code {
                None => {
                    self.tree[node.left].up = at;
                    self.tree[node.right].up = at;
                }
                Some(code) => self.leaf[usize::from(code)] = at,
            }
        }
    }

    fn update(&mut self, mut a: usize) {
        while a != ROOT {
            let weight = self.tree[a].weight;
            let mut b = a - 1;
            if self.tree[b].weight == weight {
                while self.tree[b - 1].weight == weight {
                    b -= 1;
                }
                if b > ROOT {
                    self.swap(a, b);
                    a = b;
                }
            }
            self.tree[a].weight = weight + 1;
            a = self.tree[a].up;
        }
        self.tree[ROOT].weight += 1;
    }

    fn read(&mut self, bits: &mut Bits) -> Option<u16> {
        let mut a = ROOT;
        let symbol = loop {
            a = if bits.bit()? {
                self.tree[a].right
            } else {
                self.tree[a].left
            };
            if let Some(code) = self.tree[a].code {
                break code;
            }
        };
        self.update(a);
        Some(symbol)
    }
}

/// The history every block starts with, so that its first bytes can be
/// copies too.
fn preload() -> Vec<u8> {
    let mut out = Vec::with_capacity(2 * 32 * 96 + 4 * 256);
    for k in 0..32u8 {
        for j in 0..96u8 {
            out.extend([k, j]);
        }
    }
    for j in 0..=255u8 {
        out.extend([j; 4]);
    }
    out
}

/// Undoes the optional run-length stage: the first byte is the escape;
/// escape, n, byte repeats the byte n times and escape, 0 is the escape.
#[derive(Default)]
struct RunLength {
    escape: Option<u8>,
    count: Option<u8>,
    seen_escape: bool,
}

impl RunLength {
    fn push(&mut self, value: u8, out: &mut Vec<u8>) -> Option<()> {
        let Some(escape) = self.escape else {
            self.escape = Some(value);
            return Some(());
        };
        if let Some(count) = self.count.take() {
            out.extend(std::iter::repeat_n(value, usize::from(count)));
        } else if self.seen_escape {
            self.seen_escape = false;
            if value == 0 {
                out.push(escape);
            } else {
                self.count = Some(value);
            }
        } else if value == escape {
            self.seen_escape = true;
        } else {
            out.push(value);
        }
        (out.len() <= MAX_BLOCK_OUTPUT).then_some(())
    }
}

/// One LZCOMP block. `version` is the MTX header's: version 1 has no
/// run-length stage.
fn lzcomp(block: &[u8], version: u8) -> Option<Vec<u8>> {
    const LEN_MIN: usize = 2;
    const MAX_TWO_BYTE_DISTANCE: usize = 512;
    let mut bits = Bits::new(block);
    let run_length = version != 1 && bits.bit()?;
    let mut distances = Ahuff::new(8);
    let mut lengths = Ahuff::new(8);
    let out_len = bits.value(24)? as usize;
    let mut ranges = 1u32;
    while (1usize << (3 * ranges)) < out_len {
        ranges += 1;
    }
    let dup2 = 256 + 8 * ranges as usize;
    let mut symbols = Ahuff::new(dup2 + 3);

    let mut history = preload();
    let start = history.len();
    history.reserve(out_len);
    let mut rle = RunLength::default();
    let mut out = Vec::with_capacity(if run_length { 0 } else { out_len });
    let mut emit = |value: u8, history: &mut Vec<u8>, out: &mut Vec<u8>| {
        history.push(value);
        if run_length {
            rle.push(value, out)
        } else {
            out.push(value);
            Some(())
        }
    };
    while history.len() - start < out_len {
        let symbol = usize::from(symbols.read(&mut bits)?);
        let back =
            |n: usize, history: &Vec<u8>| history.get(history.len().checked_sub(n)?).copied();
        match symbol {
            0..=255 => emit(symbol as u8, &mut history, &mut out)?,
            s if s == dup2 => emit(back(2, &history)?, &mut history, &mut out)?,
            s if s == dup2 + 1 => emit(back(4, &history)?, &mut history, &mut out)?,
            s if s == dup2 + 2 => emit(back(6, &history)?, &mut history, &mut out)?,
            _ => {
                // The length: two bits at a time, the third bit of each
                // symbol saying whether more follow; the first comes with
                // the number of three-bit distance symbols.
                let first = symbol - 256;
                let distance_symbols = first / 8 + 1;
                if distance_symbols > ranges as usize {
                    return None;
                }
                let mut chunk = first % 8;
                let mut length = 0usize;
                loop {
                    length = length << 2 | (chunk & 3);
                    if chunk & 4 == 0 {
                        break;
                    }
                    if length > out_len {
                        return None;
                    }
                    chunk = usize::from(lengths.read(&mut bits)?);
                }
                length += LEN_MIN;
                let mut distance = 0usize;
                for _ in 0..distance_symbols {
                    distance = distance << 3 | usize::from(distances.read(&mut bits)?);
                }
                distance += 1;
                if distance >= MAX_TWO_BYTE_DISTANCE {
                    length += 1;
                }
                // The distance counts back to the copy's last byte.
                let from = (history.len() + 1).checked_sub(distance + length)?;
                if history.len() - start + length > out_len {
                    return None;
                }
                for i in 0..length {
                    let value = history[from + i];
                    emit(value, &mut history, &mut out)?;
                }
            }
        }
    }
    Some(out)
}

// ---------------------------------------------------------------------------
// Compact Table Format to TrueType

struct Reader<'a> {
    data: &'a [u8],
    at: usize,
}

impl Reader<'_> {
    fn bytes(&mut self, n: usize) -> Option<&[u8]> {
        let b = self.data.get(self.at..self.at.checked_add(n)?)?;
        self.at += n;
        Some(b)
    }

    fn u8(&mut self) -> Option<u8> {
        Some(self.bytes(1)?[0])
    }

    fn u16(&mut self) -> Option<u16> {
        Some(u16::from_be_bytes(self.bytes(2)?.try_into().ok()?))
    }

    fn i16(&mut self) -> Option<i16> {
        Some(self.u16()? as i16)
    }

    /// The 255USHORT of MTX section 6.1.1.
    fn u255(&mut self) -> Option<u16> {
        Some(match self.u8()? {
            253 => self.u16()?,
            254 => 506 + u16::from(self.u8()?),
            255 => 253 + u16::from(self.u8()?),
            code => u16::from(code),
        })
    }
}

/// Tables that only hinting or screen rendering read: without the glyph
/// instructions they are dropped (and `cvt `, `hdmx` and `VDMX` are stored
/// in a predicted form we do not undo).
const DROPPED: [&[u8; 4]; 6] = [b"cvt ", b"fpgm", b"prep", b"hdmx", b"VDMX", b"DSIG"];

fn ctf_to_ttf(ctf: &[u8]) -> Option<Vec<u8>> {
    let mut r = Reader { data: ctf, at: 0 };
    let sfnt_version = r.bytes(4)?.to_vec();
    let num_tables = r.u16()?;
    r.bytes(6)?;
    let mut tables: Vec<([u8; 4], &[u8])> = Vec::new();
    for _ in 0..num_tables {
        let tag: [u8; 4] = r.bytes(4)?.try_into().ok()?;
        r.bytes(4)?; // checksum, recomputed
        let offset = u32::from_be_bytes(r.bytes(4)?.try_into().ok()?) as usize;
        let length = u32::from_be_bytes(r.bytes(4)?.try_into().ok()?) as usize;
        if &tag == b"loca" {
            continue;
        }
        tables.push((tag, ctf.get(offset..offset.checked_add(length)?)?));
    }
    let table = |tag: &[u8; 4]| tables.iter().find(|(t, _)| t == tag).map(|(_, d)| *d);
    let maxp = table(b"maxp")?;
    let num_glyphs = u16::from_be_bytes(maxp.get(4..6)?.try_into().ok()?);
    let (glyf, loca) = decode_glyf(table(b"glyf")?, num_glyphs)?;
    let mut head = table(b"head")?.to_vec();
    if head.len() < 54 {
        return None;
    }
    // Long offsets in the rebuilt `loca`; checkSumAdjustment set below.
    head[50..52].copy_from_slice(&1i16.to_be_bytes());
    head[8..12].fill(0);

    let mut out_tables: Vec<([u8; 4], Vec<u8>)> = tables
        .iter()
        .filter(|(tag, _)| !DROPPED.contains(&tag) && !matches!(tag, b"glyf" | b"head"))
        .map(|(tag, data)| (*tag, data.to_vec()))
        .collect();
    out_tables.push((*b"glyf", glyf));
    out_tables.push((*b"loca", loca));
    out_tables.push((*b"head", head));
    out_tables.sort_by_key(|(tag, _)| *tag);
    Some(write_sfnt(&sfnt_version, out_tables))
}

fn checksum(data: &[u8]) -> u32 {
    data.chunks(4).fold(0u32, |sum, chunk| {
        let mut word = [0u8; 4];
        word[..chunk.len()].copy_from_slice(chunk);
        sum.wrapping_add(u32::from_be_bytes(word))
    })
}

fn write_sfnt(version: &[u8], tables: Vec<([u8; 4], Vec<u8>)>) -> Vec<u8> {
    let n = tables.len() as u16;
    let selector = 15 - n.max(1).leading_zeros() as u16;
    let range = 16u16 << selector;
    let mut out = version.to_vec();
    for v in [n, range, selector, n * 16 - range] {
        out.extend(v.to_be_bytes());
    }
    let mut offset = out.len() + 16 * tables.len();
    let mut head_at = None;
    for (tag, data) in &tables {
        if tag == b"head" {
            head_at = Some(offset);
        }
        out.extend(tag);
        out.extend(checksum(data).to_be_bytes());
        out.extend((offset as u32).to_be_bytes());
        out.extend((data.len() as u32).to_be_bytes());
        offset += data.len().next_multiple_of(4);
    }
    for (_, data) in &tables {
        out.extend(data);
        out.resize(out.len().next_multiple_of(4), 0);
    }
    if let Some(at) = head_at {
        let adjustment = 0xB1B0_AFBAu32.wrapping_sub(checksum(&out));
        out[at + 8..at + 12].copy_from_slice(&adjustment.to_be_bytes());
    }
    out
}

/// One point of a simple glyph from its triplet: the flag byte (high bit
/// set for an off-curve point) and the bytes after it. Returns (dx, dy).
fn triplet(flag: u8, r: &mut Reader) -> Option<(i32, i32)> {
    let flag = flag & 0x7F;
    let signed = |positive: bool, v: i32| if positive { v } else { -v };
    let (x_pos, y_pos) = (flag & 1 != 0, flag & 2 != 0);
    Some(match flag {
        0..=9 => {
            let b = i32::from(r.u8()?);
            (0, signed(flag & 1 != 0, (i32::from(flag & 14) << 7) + b))
        }
        10..=19 => {
            let b = i32::from(r.u8()?);
            (
                signed(flag & 1 != 0, (i32::from((flag - 10) & 14) << 7) + b),
                0,
            )
        }
        20..=83 => {
            let b0 = i32::from(flag - 20);
            let b1 = i32::from(r.u8()?);
            (
                signed(x_pos, 1 + (b0 & 0x30) + (b1 >> 4)),
                signed(y_pos, 1 + ((b0 & 0x0C) << 2) + (b1 & 0x0F)),
            )
        }
        84..=119 => {
            let b0 = i32::from(flag - 84);
            let (b1, b2) = (i32::from(r.u8()?), i32::from(r.u8()?));
            (
                signed(x_pos, 1 + ((b0 / 12) << 8) + b1),
                signed(y_pos, 1 + (((b0 % 12) >> 2) << 8) + b2),
            )
        }
        120..=123 => {
            let (b1, b2, b3) = (i32::from(r.u8()?), i32::from(r.u8()?), i32::from(r.u8()?));
            (
                signed(x_pos, (b1 << 4) + (b2 >> 4)),
                signed(y_pos, ((b2 & 0x0F) << 8) + b3),
            )
        }
        _ => {
            let x = i32::from(r.u16()?);
            let y = i32::from(r.u16()?);
            (signed(x_pos, x), signed(y_pos, y))
        }
    })
}

/// The `glyf` and long-offset `loca` tables from the CTF glyph records.
fn decode_glyf(ctf: &[u8], num_glyphs: u16) -> Option<(Vec<u8>, Vec<u8>)> {
    const ARG_1_AND_2_ARE_WORDS: u16 = 0x0001;
    const WE_HAVE_A_SCALE: u16 = 0x0008;
    const MORE_COMPONENTS: u16 = 0x0020;
    const WE_HAVE_AN_X_AND_Y_SCALE: u16 = 0x0040;
    const WE_HAVE_A_TWO_BY_TWO: u16 = 0x0080;
    const WE_HAVE_INSTRUCTIONS: u16 = 0x0100;

    let mut r = Reader { data: ctf, at: 0 };
    let mut glyf = Vec::new();
    let mut loca = Vec::with_capacity(4 * (usize::from(num_glyphs) + 1));
    for _ in 0..num_glyphs {
        loca.extend((glyf.len() as u32).to_be_bytes());
        let contours = r.i16()?;
        if contours == 0 {
            continue;
        }
        if contours < 0 {
            // Composite: the box, then the components as in TrueType.
            glyf.extend(contours.to_be_bytes());
            glyf.extend(r.bytes(8)?);
            loop {
                let flags = r.u16()?;
                let args = if flags & ARG_1_AND_2_ARE_WORDS != 0 {
                    4
                } else {
                    2
                };
                let transform = if flags & WE_HAVE_A_SCALE != 0 {
                    2
                } else if flags & WE_HAVE_AN_X_AND_Y_SCALE != 0 {
                    4
                } else if flags & WE_HAVE_A_TWO_BY_TWO != 0 {
                    8
                } else {
                    0
                };
                glyf.extend((flags & !WE_HAVE_INSTRUCTIONS).to_be_bytes());
                glyf.extend(r.bytes(2 + args + transform)?);
                if flags & MORE_COMPONENTS == 0 {
                    if flags & WE_HAVE_INSTRUCTIONS != 0 {
                        r.u255()?;
                        r.u255()?;
                    }
                    break;
                }
            }
        } else {
            let (contours, stored_box) = if contours == 0x7FFF {
                let n = r.i16()?;
                let b = [r.i16()?, r.i16()?, r.i16()?, r.i16()?];
                (n, Some(b))
            } else {
                (contours, None)
            };
            let contours = usize::try_from(contours).ok()?;
            let mut ends = Vec::with_capacity(contours);
            let mut last: Option<u32> = None;
            for _ in 0..contours {
                let v = u32::from(r.u255()?);
                let end = match last {
                    None => v,
                    Some(prev) => prev + v,
                };
                if end > 0xFFFF {
                    return None;
                }
                ends.push(end as u16);
                last = Some(end);
            }
            let points = last.map_or(0, |e| e as usize + 1);
            let flags = r.bytes(points)?.to_vec();
            let mut deltas = Vec::with_capacity(points);
            let (mut x, mut y) = (0i32, 0i32);
            let (mut x_min, mut y_min, mut x_max, mut y_max) =
                (i32::MAX, i32::MAX, i32::MIN, i32::MIN);
            for &flag in &flags {
                let (dx, dy) = triplet(flag, &mut r)?;
                x += dx;
                y += dy;
                x_min = x_min.min(x);
                x_max = x_max.max(x);
                y_min = y_min.min(y);
                y_max = y_max.max(y);
                deltas.push((dx, dy));
            }
            r.u255()?; // pushCount
            r.u255()?; // codeSize
            let bbox = stored_box.unwrap_or(if points == 0 {
                [0; 4]
            } else {
                [x_min as i16, y_min as i16, x_max as i16, y_max as i16]
            });
            glyf.extend((contours as i16).to_be_bytes());
            for v in bbox {
                glyf.extend(v.to_be_bytes());
            }
            for end in ends {
                glyf.extend(end.to_be_bytes());
            }
            glyf.extend(0u16.to_be_bytes()); // no instructions
            // On-curve bit only: every coordinate a two-byte delta.
            glyf.extend(flags.iter().map(|f| u8::from(f & 0x80 == 0)));
            for &(dx, _) in &deltas {
                glyf.extend((dx as i16).to_be_bytes());
            }
            for &(_, dy) in &deltas {
                glyf.extend((dy as i16).to_be_bytes());
            }
        }
        glyf.resize(glyf.len().next_multiple_of(4), 0);
    }
    loca.extend((glyf.len() as u32).to_be_bytes());
    Some((glyf, loca))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn short_numbers_as_mtx_writes_them() {
        let read = |b: &[u8]| Reader { data: b, at: 0 }.u255();
        assert_eq!(read(&[7]), Some(7));
        assert_eq!(read(&[252]), Some(252));
        assert_eq!(read(&[255, 0]), Some(253));
        assert_eq!(read(&[254, 0]), Some(506));
        assert_eq!(read(&[253, 0x12, 0x34]), Some(0x1234));
        assert_eq!(read(&[253, 0x12]), None);
    }

    #[test]
    fn triplets_follow_the_table() {
        let point = |flag: u8, rest: &[u8]| triplet(flag, &mut Reader { data: rest, at: 0 });
        // Index 0: dy = -(byte), index 3: dy = +(256 + byte).
        assert_eq!(point(0, &[5]), Some((0, -5)));
        assert_eq!(point(3, &[5]), Some((0, 261)));
        // Index 11: dx = +byte; 20: both negative, four bits each, plus 1.
        assert_eq!(point(11, &[9]), Some((9, 0)));
        assert_eq!(point(20, &[0x23]), Some((-3, -4)));
        // Index 24: dy gets 17; the off-curve bit does not change the delta.
        assert_eq!(point(24 | 0x80, &[0x00]), Some((-1, -17)));
        assert_eq!(point(127, &[0x01, 0x00, 0x00, 0x02]), Some((256, 2)));
        assert_eq!(point(127, &[0x01]), None);
    }

    #[test]
    fn run_lengths_expand() {
        let mut rle = RunLength::default();
        let mut out = Vec::new();
        for b in [0xEE, 1, 0xEE, 4, 7, 0xEE, 0, 2] {
            rle.push(b, &mut out).unwrap();
        }
        assert_eq!(out, [1, 7, 7, 7, 7, 0xEE, 2]);
    }

    #[test]
    fn the_huffman_trees_keep_sibling_order() {
        for range in [8, 259, 323] {
            let mut t = Ahuff::new(range);
            for s in [0, 1, range - 1, 3, 3, 3, 0] {
                t.update(t.leaf[s]);
                let w: Vec<u64> = t.tree[ROOT..].iter().map(|n| n.weight).collect();
                assert!(w.windows(2).all(|p| p[0] >= p[1]), "{range}");
                for (i, n) in t.tree.iter().enumerate().skip(ROOT) {
                    if n.code.is_none() && i < range {
                        assert_eq!(n.weight, t.tree[n.left].weight + t.tree[n.right].weight);
                    }
                }
            }
        }
    }

    #[test]
    fn hostile_headers_are_refused() {
        assert_eq!(decode_eot(&[]), None);
        assert_eq!(decode_eot(&[0xFF; 100]), None);
        let mut eot = vec![0u8; 120];
        eot[0..4].copy_from_slice(&120u32.to_le_bytes());
        eot[4..8].copy_from_slice(&u32::MAX.to_le_bytes());
        eot[8..12].copy_from_slice(&0x0002_0002u32.to_le_bytes());
        eot[34..36].copy_from_slice(&EOT_MAGIC.to_le_bytes());
        assert_eq!(decode_eot(&eot), None);
        // Compressed, with offsets out of order.
        eot[4..8].copy_from_slice(&20u32.to_le_bytes());
        eot[12..16].copy_from_slice(&TTEMBED_TTCOMPRESSED.to_le_bytes());
        eot[100..110].copy_from_slice(&[3, 0, 0, 0, 0, 0, 50, 0, 0, 20]);
        assert_eq!(decode_eot(&eot), None);
    }
}
