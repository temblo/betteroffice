#![cfg(feature = "pdf")]

use betteroffice_pptx::{EditCtx, HyperlinkTarget, PdfOptions, Presentation};
use lopdf::{Document, Object, ObjectId};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn deck() -> Presentation {
    let mut presentation = Presentation::open(FIXTURE).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

fn dictionary<'a>(document: &'a Document, object: &'a Object) -> Option<&'a lopdf::Dictionary> {
    match object {
        Object::Dictionary(dictionary) => Some(dictionary),
        Object::Stream(stream) => Some(&stream.dict),
        Object::Reference(id) => dictionary(document, document.get_object(*id).ok()?),
        _ => None,
    }
}

fn name<'a>(dictionary: &'a lopdf::Dictionary, key: &[u8]) -> Option<&'a [u8]> {
    dictionary.get(key).ok()?.as_name().ok()
}

fn annotations(document: &Document, page: ObjectId) -> Vec<lopdf::Dictionary> {
    let page = document.get_dictionary(page).unwrap();
    let Ok(annotations) = page.get(b"Annots") else {
        return Vec::new();
    };
    let annotations = match annotations {
        Object::Reference(id) => document
            .get_object(*id)
            .unwrap()
            .as_array()
            .unwrap()
            .clone(),
        other => other.as_array().unwrap().clone(),
    };
    annotations
        .iter()
        .filter_map(|annotation| dictionary(document, annotation).cloned())
        .collect()
}

fn media_box(document: &Document, page: ObjectId) -> Vec<f32> {
    let page = document.get_dictionary(page).unwrap();
    page.get(b"MediaBox")
        .unwrap()
        .as_array()
        .unwrap()
        .iter()
        .map(|value| value.as_float().unwrap())
        .collect()
}

#[test]
fn every_shown_slide_is_a_page_of_the_slide_size_with_its_text_fonts_and_picture() {
    let presentation = deck();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert!(export.bytes.starts_with(b"%PDF-"));
    let document = Document::load_mem(&export.bytes).unwrap();
    let pages = document.get_pages();
    assert_eq!(pages.len(), 3);
    assert_eq!(export.slide_ids, presentation.slide_ids().unwrap());
    let size = presentation.slide_size().unwrap();
    let expected = [
        size.width_emu as f32 / 12_700.0,
        size.height_emu as f32 / 12_700.0,
    ];
    for page in pages.values() {
        let media = media_box(&document, *page);
        assert!(
            (media[2] - media[0] - expected[0]).abs() < 0.01,
            "{media:?}"
        );
        assert!(
            (media[3] - media[1] - expected[1]).abs() < 0.01,
            "{media:?}"
        );
    }
    let first = document.extract_text(&[1]).unwrap();
    assert!(first.contains("Office files,"), "{first}");
    assert!(first.contains("without the office."), "{first}");
    let second = document.extract_text(&[2]).unwrap();
    assert!(
        second.contains("Three formats. One resident engine."),
        "{second}"
    );

    let mut embedded_fonts = 0;
    let mut subset_names = 0;
    let mut images = 0;
    for object in document.objects.values() {
        let Some(dictionary) = dictionary(&document, object) else {
            continue;
        };
        if dictionary.has(b"FontFile2") || dictionary.has(b"FontFile3") {
            embedded_fonts += 1;
            if name(dictionary, b"FontName").is_some_and(|font| font.get(6) == Some(&b'+')) {
                subset_names += 1;
            }
        }
        if name(dictionary, b"Subtype") == Some(b"Image") {
            images += 1;
        }
    }
    assert!(embedded_fonts > 0, "the faces are embedded");
    assert_eq!(subset_names, embedded_fonts, "and subset");
    assert!(images > 0, "the logo is an image");
    assert_eq!(export.skipped_images, 0);
    assert_eq!(export.skipped_runs, 0);
}

#[test]
fn links_become_uri_and_page_links() {
    let presentation = deck();
    let ctx = EditCtx::local("test");
    let snapshot = presentation.snapshot().unwrap();
    let ids = presentation.slide_ids().unwrap();
    let stories: Vec<(String, u32)> = snapshot.slides[0]
        .shapes
        .iter()
        .flat_map(|shape| &shape.text_stories)
        .filter(|story| story.plain_text().contains("Office files,"))
        .map(|story| {
            (
                story.id.clone(),
                story.plain_text().encode_utf16().count() as u32,
            )
        })
        .collect();
    let (story, _) = &stories[0];
    presentation
        .set_text_link(
            &ctx,
            story,
            0,
            6,
            Some(&HyperlinkTarget::Url {
                href: "https://example.com/office".to_owned(),
            }),
        )
        .unwrap();
    presentation
        .set_text_link(
            &ctx,
            story,
            7,
            12,
            Some(&HyperlinkTarget::Slide {
                slide_id: ids[2].clone(),
            }),
        )
        .unwrap();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    let document = Document::load_mem(&export.bytes).unwrap();
    let pages = document.get_pages();
    let links = annotations(&document, pages[&1]);
    assert_eq!(links.len(), 2, "{links:?}");
    let uri = links
        .iter()
        .find_map(|link| {
            let action = dictionary(&document, link.get(b"A").ok()?)?;
            Some(action.get(b"URI").ok()?.as_str().ok()?.to_vec())
        })
        .unwrap();
    assert_eq!(uri, b"https://example.com/office");
    let goto = links
        .iter()
        .find_map(|link| link.get(b"Dest").ok().cloned())
        .unwrap();
    let destination = match goto {
        Object::Reference(id) => document.get_object(id).unwrap().as_array().unwrap().clone(),
        other => other.as_array().unwrap().clone(),
    };
    assert_eq!(destination[0].as_reference().unwrap(), pages[&3]);
    for link in &links {
        assert_eq!(name(link, b"Subtype"), Some(&b"Link"[..]));
    }

    let without_target = presentation
        .export_pdf(&PdfOptions {
            slide_ids: Some(vec![ids[0].clone()]),
            include_hidden: false,
        })
        .unwrap();
    let document = Document::load_mem(&without_target.bytes).unwrap();
    let links = annotations(&document, document.get_pages()[&1]);
    assert_eq!(
        links.len(),
        1,
        "a link to a slide left out has no page to go to"
    );
}

/// The demo deck with the first slide's runs linked to `targets`, in order, as external links.
fn linked_deck(targets: &[&str]) -> Presentation {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let texts = [
        "BETTEROFFICE  /  OPEN OOXML",
        "Office files,",
        "without the office.",
        "A Rust-native editing engine",
        "WASM",
    ];
    for (path, bytes) in &mut parts {
        if !path.starts_with("ppt/slides/") {
            continue;
        }
        let mut xml = String::from_utf8(bytes.clone()).unwrap();
        if path == "ppt/slides/slide1.xml" {
            for (index, text) in texts.iter().enumerate().take(targets.len()) {
                let run = format!(r#"<a:latin typeface="Arial"/></a:rPr><a:t>{text}"#);
                assert!(xml.contains(&run), "{text}");
                xml = xml.replacen(
                    &run,
                    &format!(
                        r#"<a:latin typeface="Arial"/><a:hlinkClick r:id="rIdLink{index}"/></a:rPr><a:t>{text}"#
                    ),
                    1,
                );
            }
        } else if path == "ppt/slides/_rels/slide1.xml.rels" {
            let links: String = targets
                .iter()
                .enumerate()
                .map(|(index, target)| {
                    format!(
                        r#"<Relationship Id="rIdLink{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{target}" TargetMode="External"/>"#
                    )
                })
                .collect();
            xml = xml.replace("</Relationships>", &format!("{links}</Relationships>"));
        } else {
            continue;
        }
        *bytes = xml.into_bytes();
    }
    let mut presentation = Presentation::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

#[test]
fn only_web_mail_and_phone_links_reach_the_pdf() {
    let presentation = linked_deck(&[
        "javascript:alert(1)",
        "file:///etc/passwd",
        r"\\server\share\run.exe",
        "ms-msdt:/id PCWDiagnostic",
        "HTTPS://example.com/kept",
    ]);
    let export = presentation
        .export_pdf(&PdfOptions {
            slide_ids: Some(vec![presentation.slide_ids().unwrap()[0].clone()]),
            include_hidden: false,
        })
        .unwrap();
    let document = Document::load_mem(&export.bytes).unwrap();
    let links = annotations(&document, document.get_pages()[&1]);
    let uris: Vec<Vec<u8>> = links
        .iter()
        .filter_map(|link| {
            let action = dictionary(&document, link.get(b"A").ok()?)?;
            Some(action.get(b"URI").ok()?.as_str().ok()?.to_vec())
        })
        .collect();
    assert_eq!(uris, [b"HTTPS://example.com/kept".to_vec()]);
    assert_eq!(links.len(), 1, "{links:?}");
    assert_eq!(export.skipped_links, 5, "the ms-msdt link covers two lines");

    let kept = linked_deck(&[
        "mailto:someone@example.com",
        "tel:+15550100",
        "http://example.com",
    ]);
    let export = kept
        .export_pdf(&PdfOptions {
            slide_ids: Some(vec![kept.slide_ids().unwrap()[0].clone()]),
            include_hidden: false,
        })
        .unwrap();
    let document = Document::load_mem(&export.bytes).unwrap();
    assert_eq!(annotations(&document, document.get_pages()[&1]).len(), 3);
    assert_eq!(export.skipped_links, 0);
}

#[test]
fn hidden_slides_are_left_out_unless_asked_for_or_named() {
    let presentation = deck();
    let ctx = EditCtx::local("test");
    let ids = presentation.slide_ids().unwrap();
    presentation.set_slide_hidden(&ctx, &ids[1], true).unwrap();
    let shown = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(shown.slide_ids, [ids[0].clone(), ids[2].clone()]);
    assert_eq!(
        Document::load_mem(&shown.bytes).unwrap().get_pages().len(),
        2
    );
    let all = presentation
        .export_pdf(&PdfOptions {
            slide_ids: None,
            include_hidden: true,
        })
        .unwrap();
    assert_eq!(all.slide_ids, ids);
    let named = presentation
        .export_pdf(&PdfOptions {
            slide_ids: Some(vec![ids[2].clone(), ids[1].clone()]),
            include_hidden: false,
        })
        .unwrap();
    assert_eq!(named.slide_ids, [ids[1].clone(), ids[2].clone()]);
    let document = Document::load_mem(&named.bytes).unwrap();
    assert_eq!(document.get_pages().len(), 2);
    assert!(
        document
            .extract_text(&[1])
            .unwrap()
            .contains("Three formats.")
    );
    assert!(
        presentation
            .export_pdf(&PdfOptions {
                slide_ids: Some(vec!["missing".to_owned()]),
                include_hidden: false,
            })
            .is_err()
    );
    assert!(
        presentation
            .export_pdf(&PdfOptions {
                slide_ids: Some(Vec::new()),
                include_hidden: false,
            })
            .is_err()
    );
}

#[test]
fn edits_in_the_live_deck_reach_the_export() {
    let presentation = deck();
    let ctx = EditCtx::local("test");
    let snapshot = presentation.snapshot().unwrap();
    let story = snapshot.slides[1]
        .shapes
        .iter()
        .flat_map(|shape| &shape.text_stories)
        .find(|story| story.plain_text().contains("Three formats."))
        .unwrap()
        .id
        .clone();
    presentation
        .insert_text(&ctx, &story, 0, "Edited live. ", &Default::default())
        .unwrap();
    let export = presentation
        .export_pdf(&PdfOptions {
            slide_ids: Some(vec![snapshot.slides[1].id.clone()]),
            include_hidden: false,
        })
        .unwrap();
    let document = Document::load_mem(&export.bytes).unwrap();
    assert!(
        document
            .extract_text(&[1])
            .unwrap()
            .contains("Edited live.")
    );
}

fn png_chunk(kind: &[u8], data: &[u8]) -> Vec<u8> {
    let mut chunk = (data.len() as u32).to_be_bytes().to_vec();
    chunk.extend_from_slice(kind);
    chunk.extend_from_slice(data);
    let crc = {
        let mut crc = 0xFFFF_FFFFu32;
        for byte in kind.iter().chain(data) {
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
    };
    chunk.extend_from_slice(&crc.to_be_bytes());
    chunk
}

#[test]
fn a_picture_whose_pixels_do_not_decode_is_skipped_and_the_rest_exports() {
    let presentation = deck();
    let ctx = EditCtx::local("test");
    let slide = presentation.slide_ids().unwrap()[0].clone();
    let mut header = 8u32.to_be_bytes().to_vec();
    header.extend_from_slice(&8u32.to_be_bytes());
    header.extend_from_slice(&[8, 2, 0, 0, 0]);
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    png.extend(png_chunk(b"IHDR", &header));
    png.extend(png_chunk(b"IDAT", &[0x78, 0x9c, 0xff, 0xff, 0x00]));
    png.extend(png_chunk(b"IEND", &[]));
    presentation
        .add_picture(
            &ctx,
            &slide,
            &betteroffice_pptx::PictureDraft {
                name: "Broken".to_owned(),
                rect: betteroffice_pptx::ShapeRect {
                    x: 0,
                    y: 0,
                    width: 914_400,
                    height: 914_400,
                },
                content_type: "image/png".to_owned(),
                media_bytes: png,
            },
        )
        .unwrap();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(export.skipped_images, 1);
    let document = Document::load_mem(&export.bytes).unwrap();
    assert_eq!(document.get_pages().len(), 3);
    assert!(
        document
            .extract_text(&[1])
            .unwrap()
            .contains("Office files,")
    );
}
