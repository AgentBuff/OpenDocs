//! Only explicit slide click actions can reference external HTTP(S) targets.
//! Import never opens the target, resolves it against a package path, or interprets commands.
use super::{
    attr, local_name, relationship_id_attr, report_item, xml_escaped, PptxLossReport,
    PptxReportKind, Relationship, SlideExportContext,
};
use oo_schema::presentation_v5::PresentationLink;
use quick_xml::events::BytesStart;
use std::collections::{HashMap, HashSet};

const TYPE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink";

pub(super) fn external_link(event: &BytesStart<'_>) -> bool {
    matches!(attr(event, b"Type").as_deref(), Some(TYPE | STRICT))
        && attr(event, b"Target").is_some_and(|s| oo_schema::web_link(&s).is_some())
}

pub(super) fn web_target(rel: &Relationship) -> bool {
    matches!(rel.kind.as_str(), TYPE | STRICT) && oo_schema::web_link(&rel.target).is_some()
}

const SLIDE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const STRICT_SLIDE: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/slide";
pub(super) fn slide_target(rel: &Relationship) -> bool {
    matches!(rel.kind.as_str(), SLIDE | STRICT_SLIDE)
        && rel.target.starts_with("ppt/slides/")
        && rel.target.ends_with(".xml")
}

pub(super) struct SlideLinks<'a> {
    rels: &'a HashMap<String, Relationship>,
    used: HashSet<String>,
    index: usize,
}
impl<'a> SlideLinks<'a> {
    pub fn new(rels: &'a HashMap<String, Relationship>, index: usize) -> Self {
        Self {
            rels,
            used: HashSet::new(),
            index,
        }
    }
    pub fn unsupported(&self, report: &mut PptxLossReport) {
        report.unsupported.push(report_item(
            PptxReportKind::Unsupported,
            "hyperlink",
            format!("slides[{}]", self.index),
            "链接缺少有效目标，或包含尚不支持的动作、对象或提示",
            Some("请使用网页链接或幻灯片跳转"),
        ));
    }
    pub fn read(
        &mut self,
        event: &BytesStart<'_>,
        dest: &mut Option<PresentationLink>,
        report: &mut PptxLossReport,
    ) {
        let id = relationship_id_attr(event).unwrap_or_default();
        let rel = self.rels.get(&id);
        let action = attr(event, b"action").unwrap_or_default();
        let url = match (action.as_str(), rel) {
            ("", Some(r)) if web_target(r) => r.target.clone(),
            ("ppaction://hlinksldjump", Some(r)) if slide_target(r) => {
                format!("#slide:{}", super::stable_part_id("slide", &r.target))
            }
            (jump, None) if id.is_empty() => {
                let Some(name) = jump.strip_prefix("ppaction://hlinkshowjump?jump=") else {
                    return self.unsupported(report);
                };
                let target = format!("#action:{name}");
                if !oo_schema::presentation_v5::is_slide_link(&target) {
                    return self.unsupported(report);
                }
                target
            }
            _ => return self.unsupported(report),
        };
        let tooltip = attr(event, b"tooltip").filter(|s| !s.is_empty());
        if dest.is_some()
            || tooltip
                .as_deref()
                .is_some_and(|s| !oo_schema::valid_link_tooltip(s))
            || event.attributes().any(|att| {
                !att.is_ok_and(|a| {
                    matches!(
                        local_name(a.key.as_ref()),
                        b"id" | b"tooltip" | b"history" | b"highlightClick" | b"endSnd" | b"action"
                    )
                })
            })
        {
            return self.unsupported(report);
        }
        *dest = Some(PresentationLink { url, tooltip });
        self.used.insert(id);
    }
    pub fn finish(self, report: &mut PptxLossReport) {
        for (id, rel) in self.rels {
            if (web_target(rel) || slide_target(rel)) && !self.used.contains(id) {
                self.unsupported(report);
            }
        }
    }
}

impl SlideExportContext<'_> {
    pub(super) fn click_xml(&mut self, url: &str, tooltip: Option<&str>) -> String {
        let tip = tooltip
            .map(|s| format!(r#" tooltip="{}""#, xml_escaped(s)))
            .unwrap_or_default();
        if let Some(name) = url.strip_prefix("#action:") {
            if !oo_schema::presentation_v5::is_slide_link(url) {
                return String::new();
            }
            return format!(
                r#"<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump={name}"{tip}/>"#
            );
        }
        let id = format!("rIdLink{}", self.link_index);
        self.link_index += 1;
        if let Some(slide) = url.strip_prefix("#slide:") {
            let Some(index) = self.slide_numbers.get(slide) else {
                self.report.unsupported.push(report_item(
                    PptxReportKind::Unsupported,
                    "hyperlink",
                    format!("slides[{}]", self.slide_index),
                    "链接目标幻灯片已删除",
                    None,
                ));
                return String::new();
            };
            self.relationships.push_str(&format!(
                r#"<Relationship Id="{id}" Type="{SLIDE}" Target="slide{index}.xml"/>"#
            ));
            return format!(r#"<a:hlinkClick r:id="{id}" action="ppaction://hlinksldjump"{tip}/>"#);
        }
        if oo_schema::web_link(url).is_none() {
            return String::new();
        }
        self.relationships.push_str(&format!(
            r#"<Relationship Id="{id}" Type="{TYPE}" Target="{}" TargetMode="External"/>"#,
            xml_escaped(url)
        ));
        format!(r#"<a:hlinkClick r:id="{id}"{tip}/>"#)
    }
}
