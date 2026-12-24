//! The fonts `tests/fixtures/pptx/probe-embedded-fonts` carries: Fauna One
//! (its regular face) and Poppins (its bold face alone), as PowerPoint
//! embeds them (Embedded OpenType, compressed with MicroType Express).

use std::path::PathBuf;

fn fixture() -> pptx::Presentation {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/fixtures/pptx/probe-embedded-fonts/input.pptx");
    let bytes = std::fs::read(path).expect("the fixture");
    pptx::Presentation::from_bytes(bytes, opc::Limits::default()).expect("a presentation")
}

/// Counts the drawing commands of a glyph outline.
#[derive(Default)]
struct Pen(usize);

impl ttf_parser::OutlineBuilder for Pen {
    fn move_to(&mut self, _: f32, _: f32) {
        self.0 += 1;
    }
    fn line_to(&mut self, _: f32, _: f32) {
        self.0 += 1;
    }
    fn quad_to(&mut self, _: f32, _: f32, _: f32, _: f32) {
        self.0 += 1;
    }
    fn curve_to(&mut self, _: f32, _: f32, _: f32, _: f32, _: f32, _: f32) {
        self.0 += 1;
    }
    fn close(&mut self) {}
}

#[test]
fn the_presentation_lists_each_embedded_face() {
    let p = fixture();
    let faces: Vec<(&str, [bool; 4])> = p
        .embedded_fonts
        .iter()
        .map(|f| (f.typeface.as_str(), f.faces.each_ref().map(Option::is_some)))
        .collect();
    // Slots: regular, bold, italic, bold italic.
    assert_eq!(
        faces,
        [
            ("Fauna One", [true, false, false, false]),
            ("Poppins", [false, true, false, false]),
        ]
    );
}

#[test]
fn the_embedded_faces_decode_to_fonts_with_the_slide_text() {
    let p = fixture();
    let cases = [
        // The family, its slot, text on its slide, the line split
        // (USE_TYPO_METRICS: typo ascender + line gap over the typo box).
        (
            "Fauna One",
            0,
            "Ação, coração e açúcar: MicroType Express.",
            987.0 / 1230.0,
        ),
        (
            "Poppins",
            1,
            "Poppins pedida regular: só o negrito",
            1150.0 / 1500.0,
        ),
    ];
    for (family, slot, text, split) in cases {
        let font = p
            .embedded_fonts
            .iter()
            .find(|f| f.typeface == family)
            .unwrap();
        let eot = font.faces[slot].as_deref().unwrap();
        let ttf = office_fonts::eot::decode_eot(eot).unwrap_or_else(|| panic!("{family}"));
        let face = ttf_parser::Face::parse(&ttf, 0).unwrap();
        let name = face
            .names()
            .into_iter()
            .find(|n| n.name_id == ttf_parser::name_id::FAMILY && n.is_unicode())
            .and_then(|n| n.to_string());
        assert_eq!(name.as_deref(), Some(family));
        for c in text.chars().filter(|c| !c.is_whitespace()) {
            let gid = face
                .glyph_index(c)
                .unwrap_or_else(|| panic!("{family} {c}"));
            let mut pen = Pen::default();
            face.outline_glyph(gid, &mut pen);
            assert!(pen.0 > 2, "{family} {c}: {} commands", pen.0);
        }
        let measured = office_fonts::metrics::data_line_split(&ttf, 0).unwrap();
        assert!((measured - split).abs() < 1e-4, "{family}: {measured}");
    }
}
