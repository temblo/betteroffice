use std::collections::BTreeMap;

const BASE: &[u8] = include_bytes!("../../../pptx-render/tests/fixtures/list-style-bullets.pptx");
pub const SLIDE: &str = "ppt/slides/slide1.xml";

const SHAPES: &str = r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Red box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Blue ellipse"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="4000000" y="1500000"/><a:ext cx="1500000" cy="1500000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp><p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Pair"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="5400000"><a:off x="7000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="2000000"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="5" name="Left"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="2000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00A050"/></a:solidFill></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="6" name="Right"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="2000000" y="0"/><a:ext cx="2000000" cy="2000000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF8000"/></a:solidFill></p:spPr></p:sp></p:grpSp>"#;

/// One slide holding a red box, a blue ellipse with text, and a group of two shapes whose
/// child space is twice its extent, turned 90 degrees.
pub fn deck() -> Vec<u8> {
    let mut parts: BTreeMap<String, Vec<u8>> =
        ooxml_opc::unzip_parts(BASE).unwrap().into_iter().collect();
    let xml = String::from_utf8(parts[SLIDE].clone()).unwrap();
    let start = xml.find("<p:grpSpPr/>").unwrap() + "<p:grpSpPr/>".len();
    let end = xml.find("</p:spTree>").unwrap();
    let xml = format!("{}{SHAPES}{}", &xml[..start], &xml[end..]);
    parts.insert(SLIDE.to_owned(), xml.into_bytes());
    ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
}

pub fn slide_xml(bytes: &[u8]) -> String {
    let parts: BTreeMap<String, Vec<u8>> =
        ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect();
    String::from_utf8(parts[SLIDE].clone()).unwrap()
}
