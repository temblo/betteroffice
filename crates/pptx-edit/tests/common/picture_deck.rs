use std::collections::BTreeMap;

use pptx_edit::{DeckSession, EditCtx, PictureDraft, ShapeRect};

const BASE: &[u8] = include_bytes!("../../../pptx-render/tests/fixtures/list-style-bullets.pptx");
pub const SLIDE: &str = "ppt/slides/slide1.xml";

fn crc32(bytes: &[u8]) -> u32 {
    let mut crc = 0xFFFF_FFFF_u32;
    for byte in bytes {
        crc ^= u32::from(*byte);
        for _ in 0..8 {
            crc = if crc & 1 == 1 {
                (crc >> 1) ^ 0xEDB8_8320
            } else {
                crc >> 1
            };
        }
    }
    !crc
}

fn chunk(out: &mut Vec<u8>, kind: &[u8], data: &[u8]) {
    out.extend((data.len() as u32).to_be_bytes());
    let start = out.len();
    out.extend(kind);
    out.extend(data);
    let crc = crc32(&out[start..]);
    out.extend(crc.to_be_bytes());
}

/// An RGB PNG whose pixels `pixel` paints, stored without compression.
pub fn png(width: u32, height: u32, pixel: impl Fn(u32, u32) -> [u8; 3]) -> Vec<u8> {
    let mut raw = Vec::new();
    for y in 0..height {
        raw.push(0);
        for x in 0..width {
            raw.extend(pixel(x, y));
        }
    }
    let mut zlib = vec![0x78, 0x01];
    let blocks: Vec<&[u8]> = raw.chunks(65_535).collect();
    for (index, block) in blocks.iter().enumerate() {
        zlib.push(u8::from(index + 1 == blocks.len()));
        let length = block.len() as u16;
        zlib.extend(length.to_le_bytes());
        zlib.extend((!length).to_le_bytes());
        zlib.extend(*block);
    }
    let (mut a, mut b) = (1_u32, 0_u32);
    for byte in &raw {
        a = (a + u32::from(*byte)) % 65_521;
        b = (b + a) % 65_521;
    }
    zlib.extend(((b << 16) | a).to_be_bytes());
    let mut header = Vec::new();
    header.extend(width.to_be_bytes());
    header.extend(height.to_be_bytes());
    header.extend([8, 2, 0, 0, 0]);
    let mut out = b"\x89PNG\r\n\x1a\n".to_vec();
    chunk(&mut out, b"IHDR", &header);
    chunk(&mut out, b"IDAT", &zlib);
    chunk(&mut out, b"IEND", &[]);
    out
}

/// Four colored quadrants, so a crop shows which part of the image stays.
pub fn quadrants(width: u32, height: u32) -> Vec<u8> {
    png(width, height, |x, y| {
        match (x * 2 / width, y * 2 / height) {
            (0, 0) => [220, 40, 40],
            (1, 0) => [40, 160, 60],
            (0, _) => [40, 80, 220],
            _ => [240, 200, 40],
        }
    })
}

pub const PICTURE_RECT: ShapeRect = ShapeRect {
    x: 1_000_000,
    y: 1_000_000,
    width: 4_000_000,
    height: 2_000_000,
};

/// A deck whose first slide holds a 400 by 200 picture named "Photo", saved so the picture comes
/// from the file.
pub fn deck() -> Vec<u8> {
    let session = DeckSession::open(BASE, 9_100).unwrap();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    session
        .add_picture(
            &EditCtx::local("test"),
            &slide,
            &PictureDraft {
                name: "Photo".into(),
                rect: PICTURE_RECT,
                content_type: "image/png".into(),
                media_bytes: quadrants(400, 200),
            },
        )
        .unwrap();
    session.save().unwrap()
}

pub fn part(bytes: &[u8], name: &str) -> Vec<u8> {
    let parts: BTreeMap<String, Vec<u8>> =
        ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect();
    parts[name].clone()
}

pub fn slide_xml(bytes: &[u8]) -> String {
    String::from_utf8(part(bytes, SLIDE)).unwrap()
}
