//! DrawingML uses the uncropped source axes. The flip belongs to the frame,
//! after srcRect and before rotation. Both empty and paired tags are legal.
use super::{
    attr, report_item, xml_escaped, PptxError, PptxLossReport, PptxReportKind, SlideNodeDraft,
};
use oo_schema::presentation_v5::{
    ColorRef, ImageCrop, ImageNode, NodeTransform, PresentationTextStyle, Rgba, SceneNode,
    SceneNodeKind,
};
use quick_xml::events::BytesStart;

#[derive(Default)]
pub(super) struct Picture {
    crop: Option<ImageCrop>,
    flip_h: bool,
    flip_v: bool,
    pub(super) description: Option<String>,
}

fn flag(event: &BytesStart<'_>, key: &[u8]) -> Result<bool, PptxError> {
    match attr(event, key).as_deref() {
        None | Some("0" | "false") => Ok(false),
        Some("1" | "true") => Ok(true),
        _ => Err(PptxError::InvalidStructure("图片翻转标记无效".into())),
    }
}

fn edge(event: &BytesStart<'_>, key: &[u8]) -> Result<f64, PptxError> {
    let Some(raw) = attr(event, key) else {
        return Ok(0.0);
    };
    let value = if let Some(percent) = raw.strip_suffix('%') {
        percent.parse::<f64>().ok().map(|n| n / 100.0)
    } else {
        raw.parse::<i32>().ok().map(|n| f64::from(n) / 100_000.0)
    };
    value
        .filter(|v| v.is_finite())
        .ok_or_else(|| PptxError::InvalidStructure("图片裁剪比例无效".into()))
}

pub(super) fn read(
    draft: &mut SlideNodeDraft,
    local: &[u8],
    event: &BytesStart<'_>,
    report: &mut PptxLossReport,
) -> Result<(), PptxError> {
    let picture = &mut draft.picture;
    let unsupported = match local {
        b"cNvPr" => {
            picture.description = attr(event, b"descr").or_else(|| attr(event, b"title"));
            false
        }
        b"xfrm" => {
            picture.flip_h = flag(event, b"flipH")?;
            picture.flip_v = flag(event, b"flipV")?;
            if let Some(raw) = attr(event, b"rot") {
                draft.transform.rotation = f64::from(
                    raw.parse::<i32>()
                        .map_err(|_| PptxError::InvalidStructure("图片旋转角度无效".into()))?,
                ) / 60_000.0;
            }
            false
        }
        b"srcRect" | b"fillRect" => {
            let crop = ImageCrop {
                left: edge(event, b"l")?,
                top: edge(event, b"t")?,
                right: edge(event, b"r")?,
                bottom: edge(event, b"b")?,
            };
            if local == b"fillRect" {
                crop != ImageCrop::default()
            } else if [crop.left, crop.right, crop.top, crop.bottom]
                .iter()
                .any(|v| *v < 0.0)
                || crop.left + crop.right >= 1.0
                || crop.top + crop.bottom >= 1.0
            {
                true
            } else {
                picture.crop.replace(crop).is_some()
            }
        }
        b"tile" => true,
        _ => false,
    };
    if unsupported {
        report.unsupported.push(report_item(
            PptxReportKind::Unsupported,
            "imageConfig",
            &draft.id,
            "图片含重复或超出原图的裁剪、填充偏移或平铺",
            Some("请使用原图内的矩形裁剪和拉伸填充"),
        ));
    }
    Ok(())
}

impl Picture {
    pub(super) fn image(&mut self, asset_id: String) -> ImageNode {
        ImageNode {
            asset_id,
            original_asset_id: None,
            crop: self.crop.take().unwrap_or_default(),
            flip_h: self.flip_h,
            flip_v: self.flip_v,
            caption: None,
        }
    }
}

pub(super) fn parameters(alt_text: Option<&str>) -> String {
    alt_text
        .map(|s| format!(r#" descr="{}""#, xml_escaped(s)))
        .unwrap_or_default()
}

// A cNvPr title is accessibility metadata, not a visible caption. Put a
// normal editable text box over the bottom of the picture. Its centre must
// follow the picture's rotation, but the letters must never be mirrored.
fn caption_frame(t: &NodeTransform) -> NodeTransform {
    let height = t.height.round().min(254_000.0);
    let offset = (t.height.round() - height) / 2.0;
    let rotation = (t.rotation * 60_000.0).round() / 60_000.0;
    let (sin, cos) = rotation.to_radians().sin_cos();
    NodeTransform {
        x: (t.x.round() - offset * sin).round(),
        y: (t.y.round() + offset * (1.0 + cos)).round(),
        width: t.width.round(),
        height,
        rotation,
    }
}

fn caption_name(picture_id: u32) -> String {
    format!("AgentBuff Office 图片题注 {picture_id}")
}

pub(super) fn caption_xml(node: &SceneNode, text: &str) -> String {
    let name = caption_name(super::numeric_id(&node.id));
    let id = super::numeric_id(&name);
    let NodeTransform {
        x,
        y,
        width,
        height,
        rotation,
    } = caption_frame(&node.transform);
    let rot = (rotation * 60_000.0).round();
    let text = xml_escaped(text);
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="{rot}"><a:off x="{x}" y="{y}"/><a:ext cx="{width}" cy="{height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="172131"><a:alpha val="65000"/></a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" anchor="ctr" lIns="63500" rIns="63500" tIns="0" bIns="0" horzOverflow="clip" vertOverflow="clip"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr sz="1000"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

// A foreign, moved or independently styled text box stays a separate node.
pub(super) fn take_caption(previous: Option<&mut SceneNode>, draft: &SlideNodeDraft) -> bool {
    let Some(node) = previous else { return false };
    let SceneNodeKind::Image(image) = &mut node.kind else {
        return false;
    };
    let Some(id) = node.id.rsplit('-').next().and_then(|s| s.parse().ok()) else {
        return false;
    };
    let Some(name) = draft.name.as_deref() else {
        return false;
    };
    // Files exported before the Office rename use the old caption name and ID.
    if (name != caption_name(id) && name != format!("AgentBuff Docs 图片题注 {id}"))
        || draft
            .id
            .rsplit('-')
            .next()
            .and_then(|s| s.parse::<u32>().ok())
            != Some(super::numeric_id(name))
        || image.caption.is_some()
        || draft.parent_id != node.parent_id
        || draft.transform != caption_frame(&node.transform)
        || draft.slide_number.is_some()
        || draft.runs.len() != 1
        || draft.runs[0].style
            != (PresentationTextStyle {
                font_size: Some(10.0),
                color: Some(ColorRef::Rgba(Rgba {
                    r: 255,
                    g: 255,
                    b: 255,
                    a: 255,
                })),
                ..Default::default()
            })
    {
        return false;
    }
    image.caption = Some(draft.text.clone());
    true
}

pub(super) fn source_rect(crop: &ImageCrop, id: &str, report: &mut PptxLossReport) -> String {
    if crop == &ImageCrop::default() {
        return String::new();
    }
    let [l, t, r, b] =
        [crop.left, crop.top, crop.right, crop.bottom].map(|n| (n * 100_000.0).round() as u32);
    if l + r >= 100_000 || t + b >= 100_000 {
        report.unsupported.push(report_item(
            PptxReportKind::Unsupported,
            "imageCrop",
            id,
            "图片裁剪超出 PPTX 精度",
            Some("扩大可见区域后导出"),
        ));
        return String::new();
    }
    format!(r#"<a:srcRect l="{l}" t="{t}" r="{r}" b="{b}"/>"#)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn accepts_percent_and_rejects_invalid_or_unmapped_picture_geometry() {
        let mut node = SlideNodeDraft::default();
        let mut report = PptxLossReport::default();
        let rect = BytesStart::new("srcRect").with_attributes([("t", "12.5%"), ("b", "32500")]);
        read(&mut node, b"srcRect", &rect, &mut report).unwrap();
        assert_eq!(node.picture.crop.as_ref().unwrap().top, 0.125);
        assert_eq!(node.picture.crop.as_ref().unwrap().bottom, 0.325);
        for n in ["NaN%", "1.3", "invalid"] {
            assert!(read(
                &mut node,
                b"srcRect",
                &BytesStart::new("srcRect").with_attributes([("t", n)]),
                &mut report
            )
            .is_err());
        }
        assert!(read(
            &mut node,
            b"xfrm",
            &BytesStart::new("xfrm").with_attributes([("flipH", "2")]),
            &mut report
        )
        .is_err());
        assert!(report.unsupported.is_empty());
        for (key, n) in [
            ("srcRect", "-1"),
            ("srcRect", "100000"),
            ("fillRect", "1"),
            ("srcRect", "1"),
        ] {
            read(
                &mut node,
                key.as_bytes(),
                &BytesStart::new(key).with_attributes([("l", n)]),
                &mut report,
            )
            .unwrap();
        }
        assert_eq!(report.unsupported.len(), 4);
    }
}
