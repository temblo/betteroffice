use std::collections::BTreeMap;

const BASE: &[u8] = include_bytes!("../../../pptx-render/tests/fixtures/list-style-bullets.pptx");
pub const SLIDE: &str = "ppt/slides/slide1.xml";
const SLIDE_RELS: &str = "ppt/slides/_rels/slide1.xml.rels";
const MASTER: &str = "ppt/slideMasters/slideMaster1.xml";

const LINKED_BOX: &str = r#"<p:sp><p:nvSpPr><p:cNvPr id="6" name="Links"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="609600" y="5600000"/><a:ext cx="5715000" cy="800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Visit </a:t></a:r><a:r><a:rPr lang="en-US" sz="2000"><a:hlinkClick r:id="rId9"/></a:rPr><a:t>our site</a:t></a:r><a:r><a:rPr lang="en-US" sz="2000"><a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr><a:t> today</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Second line</a:t></a:r></a:p></p:txBody></p:sp>"#;

/// The list-style fixture with a PowerPoint-like body style, whose first level hangs
/// its bullet, and a text box holding a source link and a highlight.
pub fn deck() -> Vec<u8> {
    let mut parts: BTreeMap<String, Vec<u8>> =
        ooxml_opc::unzip_parts(BASE).unwrap().into_iter().collect();
    let edit = |parts: &mut BTreeMap<String, Vec<u8>>, part: &str, from: &str, to: &str| {
        let xml = String::from_utf8(parts[part].clone()).unwrap();
        assert!(xml.contains(from), "{part} lacks {from}");
        parts.insert(part.to_owned(), xml.replacen(from, to, 1).into_bytes());
    };
    edit(
        &mut parts,
        MASTER,
        "<p:bodyStyle><a:lvl1pPr >",
        r#"<p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="•"/>"#,
    );
    edit(
        &mut parts,
        SLIDE,
        "</p:spTree>",
        &format!("{LINKED_BOX}</p:spTree>"),
    );
    edit(
        &mut parts,
        SLIDE_RELS,
        "</Relationships>",
        r#"<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/source" TargetMode="External"/></Relationships>"#,
    );
    ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
}

pub fn slide_xml(bytes: &[u8]) -> String {
    let parts: BTreeMap<String, Vec<u8>> =
        ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect();
    String::from_utf8(parts[SLIDE].clone()).unwrap()
}
