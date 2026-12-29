//! Editable Word drawing groups. The group's own children (including Word's
//! connection references) are authoritative when a file is re-imported.
use super::*;
use oo_schema::{DocumentModel, PageSetup};
use serde_json::{json, Value};
use std::collections::{HashMap, HashSet};

const GROUP: &str = "AgentBuff Group ";
const DIAGRAM: &str = "AgentBuff Diagram ";
pub(super) const SIDES: [&str; 4] = ["top", "left", "bottom", "right"];
const LIMIT: usize = 32;
const GAP: u32 = 24;

fn raw(block: &DocumentBlock) -> Option<&Value> {
    if let BlockData::Extension(ext) = &block.data {
        if ext.type_id == "oo.shape"
            && Floating::from_raw(&ext.raw).is_none()
            && block.children.is_empty()
            && !matches!(ext.raw["wrapSide"].as_str(), Some("left" | "right"))
        {
            return Some(&ext.raw);
        }
    }
    None
}

pub(super) fn edges<'a>(
    id: &'a str,
    data: &'a Value,
) -> impl Iterator<Item = (&'a str, usize, usize, bool)> {
    data["connections"]
        .as_array()
        .filter(|v| v.len() <= LIMIT)
        .into_iter()
        .flatten()
        .filter_map(move |c| {
            let target = c["target"].as_str()?;
            if c["source"].as_str() != Some(id) || id == target {
                return None;
            }
            let side = |key: &str| SIDES.iter().position(|v| Some(*v) == c[key].as_str());
            let straight = match c["line"].as_str()? {
                "straight" => true,
                "elbow" => false,
                _ => return None,
            };
            Some((target, side("start")?, side("end")?, straight))
        })
}

// A run of connected but ungrouped shapes needs a shared Word coordinate
// space. Keep it distinguishable from an explicit user group.
pub(crate) fn span(
    ids: &[String],
    blocks: &HashMap<&str, &DocumentBlock>,
    breaks: &HashSet<&str>,
) -> Option<(usize, bool)> {
    let first = raw(blocks.get(ids.first()?.as_str())?)?;
    if let Some(members) = first["groupMembers"].as_array() {
        let size = members.len();
        if !(2..=LIMIT).contains(&size) || size > ids.len() {
            return None;
        }
        for (i, member) in members.iter().enumerate() {
            let id = ids[i].as_str();
            if member.as_str() != Some(id)
                || (i > 0 && breaks.contains(id))
                || raw(blocks.get(id)?)?["groupMembers"] != first["groupMembers"]
            {
                return None;
            }
        }
        return Some((size, true));
    }
    let mut end = 0;
    let mut run = Vec::new();
    for (i, id) in ids.iter().take(LIMIT).enumerate() {
        if i > 0 && breaks.contains(id.as_str()) {
            break;
        }
        let Some(data) = blocks.get(id.as_str()).and_then(|b| raw(b)) else {
            break;
        };
        if data["groupMembers"].is_array() {
            break;
        }
        run.push((id, data));
    }
    for (i, (id, data)) in run.iter().enumerate() {
        for (target, _, _, _) in edges(id, data) {
            if let Some(j) = run.iter().position(|(name, _)| name.as_str() == target) {
                // A later disjoint pair must not capture earlier objects.
                if i.min(j) == 0 || i.min(j) < end {
                    end = end.max(i.max(j) + 1);
                }
            }
        }
    }
    (end >= 2).then_some((end, false))
}

struct Frame<'a> {
    id: u32,
    x: u32,
    y: u32,
    shape: Shape<'a>,
}
impl Frame<'_> {
    fn port(&self, side: usize) -> (u32, u32) {
        let (w, h) = self.shape.extent();
        let (x, y) = match side {
            0 => (w / 2, 0),
            1 => (0, h / 2),
            2 => (w / 2, h),
            _ => (w, h / 2),
        };
        (self.x + x, self.y + y)
    }
    fn site(&self, side: usize) -> usize {
        let s = &self.shape;
        site_index(side, s.angle, s.flip_x, s.flip_y)
    }
}
fn site_index(side: usize, angle: u32, flip_x: bool, flip_y: bool) -> usize {
    // Quarter turns are baked into the path, half turns remain on a:xfrm.
    let flip = if angle.is_multiple_of(180) {
        if side.is_multiple_of(2) {
            flip_y
        } else {
            flip_x
        }
    } else if side.is_multiple_of(2) {
        flip_x
    } else {
        flip_y
    };
    if flip ^ (angle == 180) {
        (side + 2) % 4
    } else {
        side
    }
}

pub(crate) fn append(
    xml: &mut String,
    members: &[(usize, &DocumentBlock)],
    explicit: bool,
    page: Option<&PageSetup>,
    boundary: &str,
    next: &mut u32,
    document: &DocumentModel,
) {
    let group_id = *next;
    *next += 1;
    let (width, height) = page.map_or((624, 864), |p| {
        (
            ((p.width - p.margin_left - p.margin_right) * 4. / 3.).max(32.) as u32,
            ((p.height - p.margin_top - p.margin_bottom) * 4. / 3.).max(32.) as u32,
        )
    });
    let mut y = 0;
    let mut right = 0;
    let mut left = width;
    let mut frames = Vec::new();
    let mut starts = String::new();
    let mut ends = String::new();
    for (i, b) in members {
        let (open, close) = crate::references::block_bookmarks(document, &b.id, *i);
        starts.push_str(&open);
        ends.push_str(&close);
        let shape = Shape::from_raw(raw(b).unwrap());
        let (w, h) = shape.extent();
        let spare = width.saturating_sub(w);
        let x = match shape.align {
            "right" => spare,
            "center" => spare / 2,
            _ => shape.offset_x.min(spare),
        };
        y += shape.offset_y;
        frames.push(Frame {
            id: *next,
            x,
            y,
            shape,
        });
        *next += 1;
        right = right.max(x + w);
        left = left.min(x);
        y += h + GAP;
    }
    y -= GAP;
    // Writer scales the bounds of the visible children to fit the group.
    // Keep empty paragraph margins outside its child coordinate space.
    for (k, (_, b)) in members.iter().enumerate() {
        for (target, start, end, straight) in edges(&b.id, raw(b).unwrap()) {
            if straight || start != end {
                continue;
            }
            if let Some(j) = members.iter().position(|(_, other)| other.id == target) {
                let (a, b) = (frames[k].port(start), frames[j].port(end));
                match start {
                    1 => left = left.min(a.0.min(b.0).saturating_sub(18)),
                    3 => right = right.max(a.0.max(b.0) + 18),
                    2 => y = y.max(a.1.max(b.1) + 18),
                    _ => {}
                }
            }
        }
    }
    let top = frames.first().map_or(0, |f| f.y);
    for frame in &mut frames {
        frame.x -= left;
        frame.y -= top;
    }
    right -= left;
    y -= top;
    let indent = left * 15;
    let before = top * 15;
    let scale = (width as f64 / right as f64)
        .min(height.saturating_sub(12) as f64 / y as f64)
        .min(1.);
    let (w, h) = (right * EMU, y * EMU);
    let (cx, cy) = ((w as f64 * scale) as u32, (h as f64 * scale) as u32);
    let name = if explicit { GROUP } else { DIAGRAM };
    let _ = write!(
        xml,
        r#"<w:p><w:pPr><w:spacing w:before="{before}" w:after="0"/><w:ind w:left="{indent}"/><w:jc w:val="left"/>{boundary}</w:pPr>{starts}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{group_id}" name="{name}{group_id}"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/><a:chOff x="0" y="0"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></wpg:grpSpPr>"#
    );
    for (frame, (_, b)) in frames.iter().zip(members) {
        append_shape(
            xml,
            &frame.shape,
            Some((
                frame.id,
                frame.x,
                frame.y,
                &crate::references::block_anchor(&b.id),
            )),
        );
    }
    for (frame, (_, b)) in frames.iter().zip(members) {
        for (target, start, end, straight) in edges(&b.id, raw(b).unwrap()) {
            if let Some(index) = members.iter().position(|(_, other)| other.id == target) {
                connector(xml, *next, frame, start, &frames[index], end, straight);
                *next += 1;
            }
        }
    }
    let _ = write!(
        xml,
        "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>{ends}</w:p>"
    );
}

fn connector(
    xml: &mut String,
    id: u32,
    from: &Frame<'_>,
    start: usize,
    to: &Frame<'_>,
    end: usize,
    straight: bool,
) {
    let (ax, ay) = from.port(start);
    let (bx, by) = to.port(end);
    let (a, b) = (from.id, to.id);
    let (i, j) = (from.site(start), to.site(end));
    let color = &from.shape.stroke[1..];
    let mut points = vec![(ax, ay)];
    if !straight {
        if start == end {
            match start {
                0 | 2 => {
                    let y = if start == 0 {
                        ay.min(by).saturating_sub(18)
                    } else {
                        ay.max(by) + 18
                    };
                    points.extend([(ax, y), (bx, y)]);
                }
                _ => {
                    let x = if start == 1 {
                        ax.min(bx).saturating_sub(18)
                    } else {
                        ax.max(bx) + 18
                    };
                    points.extend([(x, ay), (x, by)]);
                }
            }
        } else if start % 2 != end % 2 {
            points.push(if start.is_multiple_of(2) {
                (ax, by)
            } else {
                (bx, ay)
            });
        } else if start.is_multiple_of(2) {
            let y = (ay + by) / 2;
            points.extend([(ax, y), (bx, y)]);
        } else {
            let x = (ax + bx) / 2;
            points.extend([(x, ay), (x, by)]);
        }
    }
    points.push((bx, by));
    let x = points.iter().map(|p| p.0).min().unwrap();
    let y = points.iter().map(|p| p.1).min().unwrap();
    let w = ((points.iter().map(|p| p.0).max().unwrap() - x) * EMU).max(1);
    let h = ((points.iter().map(|p| p.1).max().unwrap() - y) * EMU).max(1);
    let kind = if straight { "straight" } else { "elbow" };
    let _ = write!(
        xml,
        r#"<wps:wsp><wps:cNvPr id="{id}" name="AgentBuff Connector {kind} {id} {a} {i} {b} {j}"/><wps:cNvCnPr><a:stCxn id="{a}" idx="{i}"/><a:endCxn id="{b}" idx="{j}"/></wps:cNvCnPr><wps:spPr><a:xfrm><a:off x="{}" y="{}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="{w}" h="{h}" fill="none">"#,
        x * EMU,
        y * EMU
    );
    for (k, (px, py)) in points.into_iter().enumerate() {
        let cmd = if k == 0 { "moveTo" } else { "lnTo" };
        let _ = write!(
            xml,
            r#"<a:{cmd}><a:pt x="{}" y="{}"/></a:{cmd}>"#,
            (px - x) * EMU,
            (py - y) * EMU
        );
    }
    let _ = write!(
        xml,
        r#"</a:path></a:pathLst></a:custGeom><a:noFill/><a:ln w="19050"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>"#
    );
}

#[derive(Default)]
pub(crate) struct Member {
    pub id: Option<u32>,
    original_id: Option<u32>,
    flattened: bool,
    pub start: Option<(u32, usize)>,
    pub end: Option<(u32, usize)>,
    pub connector: bool,
    pub straight: bool,
    pub anchor: Option<String>,
}

impl Member {
    // Writer converts custom connectors into plain paths and allocates
    // fresh IDs. Only use names inside this group if no native connector
    // properties survived. Native edits, even disconnection, take priority.
    pub(super) fn name(&mut self, label: &str) {
        if label.starts_with(NAME) || label.starts_with(BOX) {
            self.original_id = label.split_whitespace().nth(3).and_then(|n| n.parse().ok());
        }
        let Some(name) = label.strip_prefix("AgentBuff Connector ") else {
            return;
        };
        let mut parts = name.split_whitespace();
        self.straight = match parts.next() {
            Some("straight") => true,
            Some("elbow") => false,
            _ => return,
        };
        let Some(_) = parts.next().and_then(|id| id.parse::<u32>().ok()) else {
            return;
        };
        let mut pair = || {
            Some((
                parts.next()?.parse::<u32>().ok()?,
                parts.next()?.parse::<usize>().ok()?,
            ))
        };
        self.start = pair();
        self.end = pair();
        self.connector = true;
        self.flattened = true;
    }
    pub(super) fn native(&mut self) {
        self.connector = true;
        self.flattened = false;
        self.start = None;
        self.end = None;
    }
}

pub(crate) struct Group {
    pub shapes: Vec<WordShape>,
    links: Vec<Member>,
    explicit: bool,
}
pub(super) fn read(reader: &mut Reader<&[u8]>, name: &str) -> Result<Group, DocxError> {
    let mut group = Group {
        shapes: vec![],
        links: vec![],
        explicit: !name.starts_with(DIAGRAM),
    };
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"wsp" => {
                let mut shape = read_shape(reader, "")?;
                let Some(member) = shape.member.take() else {
                    return Err(DocxError::UnsupportedBlock("group member without ID"));
                };
                if member.connector {
                    if group.links.len() >= LIMIT * LIMIT {
                        return Err(DocxError::UnsupportedBlock("too many connectors"));
                    }
                    group.links.push(*member);
                } else {
                    if group.shapes.len() >= LIMIT {
                        return Err(DocxError::UnsupportedBlock("too many shapes in group"));
                    }
                    shape.member = Some(member);
                    group.shapes.push(shape);
                }
            }
            Event::Start(e)
                if matches!(
                    local_name(&e).as_slice(),
                    b"pic" | b"grpSp" | b"graphicFrame" | b"wgp"
                ) =>
            {
                return Err(DocxError::UnsupportedBlock("mixed or nested shape group"))
            }
            Event::End(e) if end_local_name(&e) == b"wgp" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("wpg:wgp")),
            _ => {}
        }
    }
    if group.shapes.is_empty() {
        return Err(DocxError::UnsupportedBlock("empty group"));
    }
    Ok(group)
}

pub(crate) fn member_id(base: &str, i: usize) -> String {
    if i == 0 {
        base.to_owned()
    } else {
        format!("{base}-member-{i}")
    }
}
impl Group {
    pub(crate) fn position(&mut self, x: f32, y: f32) {
        let px = |pt: f32| (pt * 4. / 3.).round().clamp(0., 960.) as u32;
        for shape in &mut self.shapes {
            shape.offset_x = shape.offset_x.saturating_add(px(x));
            shape.offset_y = shape.offset_y.saturating_add(px(y));
        }
    }
    pub(crate) fn insert(self, doc: &mut DocumentModel, base: &str) {
        let ids: Vec<_> = (0..self.shapes.len()).map(|i| member_id(base, i)).collect();
        let mut links = vec![Vec::new(); ids.len()];
        let lookup = |(id, site): (u32, usize), flattened: bool| {
            if site >= SIDES.len() {
                return None;
            }
            let mut matches = self.shapes.iter().enumerate().filter(|(_, s)| {
                s.member
                    .as_ref()
                    .and_then(|m| if flattened { m.original_id } else { m.id })
                    == Some(id)
            });
            let (i, s) = matches.next()?;
            if matches.next().is_some() {
                return None;
            }
            Some((i, SIDES[site_index(site, s.angle, s.flip_x, s.flip_y)]))
        };
        for edge in self.links {
            if let (Some((a, start)), Some((b, end))) = (
                edge.start.and_then(|s| lookup(s, edge.flattened)),
                edge.end.and_then(|s| lookup(s, edge.flattened)),
            ) {
                if a != b && links[a].len() < LIMIT {
                    links[a].push(json!({"source":ids[a],"target":ids[b],"start":start,"end":end,"line":if edge.straight{"straight"}else{"elbow"}}));
                }
            }
        }
        let mut y = 0;
        for (i, mut shape) in self.shapes.into_iter().enumerate() {
            let pos = shape.offset_y;
            shape.offset_x = shape.offset_x.min(960);
            shape.offset_y = pos.saturating_sub(y).min(960);
            y = pos
                .saturating_add(if shape.angle.is_multiple_of(180) {
                    shape.height
                } else {
                    shape.width
                })
                .saturating_add(GAP);
            let mut block = shape.block(ids[i].clone(), &BlockAlignment::Left);
            if let BlockData::Extension(ext) = &mut block.data {
                if self.explicit && ids.len() > 1 {
                    ext.raw["groupMembers"] = json!(ids);
                }
                if !links[i].is_empty() {
                    ext.raw["connections"] = json!(links[i]);
                }
            }
            doc.root.push(block.id.clone());
            doc.blocks.push(block);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Read};
    fn fixture(grouped: bool) -> DocumentModel {
        let mut doc = DocumentModel::default();
        for (id, name, text_box) in [("one", "矩形节点", false), ("two", "文本框节点", true)]
        {
            let mut data = json!({"shapeKind":"rectangle","textBox":text_box,"label":name,"width":200,"height":92,"align":"left","offsetX":40,"offsetY":10});
            if grouped {
                data["groupMembers"] = json!(["one", "two"]);
            }
            if id == "one" {
                data["connections"] = json!([{"source":"one","target":"two","start":"right","end":"right","line":"elbow"}]);
            }
            doc.root.push(id.into());
            doc.blocks.push(DocumentBlock {
                id: id.into(),
                kind: DocumentBlockKind::Extension {
                    type_id: "oo.shape".into(),
                },
                presentation: Default::default(),
                content: None,
                children: vec![],
                data: BlockData::Extension(BlockExtension {
                    type_id: "oo.shape".into(),
                    raw: data,
                }),
            });
        }
        doc.references.bookmarks.push(oo_schema::DocumentBookmark {
            id: "mark1".into(),
            block_id: "two".into(),
            name: "第二个对象".into(),
        });
        doc
    }
    fn extract(bytes: &[u8]) -> String {
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        archive
            .by_name("word/document.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        xml
    }
    #[test]
    fn word_group_and_connectors_are_editable_and_retargeted() {
        for explicit in [true, false] {
            let bytes = crate::write_docx(&fixture(explicit)).unwrap();
            let xml = extract(&bytes);
            assert_eq!(xml.matches("<wpg:wgp ").count(), 1);
            assert_eq!(xml.matches("<wps:cNvPr ").count(), 3);
            assert!(xml.contains("<a:stCxn ") && xml.contains("<a:endCxn "));
            let doc = crate::parse_docx(&bytes, "test").unwrap();
            assert_eq!(doc.root.len(), 2);
            let first = raw(&doc.blocks[0]).unwrap();
            let second = raw(&doc.blocks[1]).unwrap();
            assert_eq!(first["label"], "矩形节点");
            assert_eq!(second["label"], "文本框节点");
            assert_eq!(second["offsetX"], 40);
            assert_eq!(second["offsetY"], 10);
            assert_eq!(
                first["connections"],
                json!([{"source":doc.root[0],"target":doc.root[1],"start":"right","end":"right","line":"elbow"}])
            );
            assert_eq!(first["groupMembers"].is_array(), explicit);
            if explicit {
                assert_eq!(second["groupMembers"], json!(doc.root));
            }
            assert_eq!(doc.references.bookmarks[0].block_id, doc.root[1]);
            let edited = xml
                .replace("矩形节点", "Word 已修改")
                .replace("<a:endCxn id=\"", "<a:endCxn id=\"999");
            let (changed, _) = crate::document::parse_document(
                &edited,
                &crate::styles::StyleSheet::default(),
                "test",
                &HashMap::new(),
            )
            .unwrap();
            assert_eq!(raw(&changed.blocks[0]).unwrap()["label"], "Word 已修改");
            assert!(raw(&changed.blocks[0]).unwrap()["connections"].is_null());
        }
    }
    #[test]
    fn external_actions_are_safe_and_word_relationships_are_live() {
        for grouped in [true, false] {
            let mut doc = fixture(grouped);
            let BlockData::Extension(ext) = &mut doc.blocks[0].data else {
                panic!()
            };
            ext.raw["actionUrl"] = "https://example.org/guide?a=1&b=2".into();
            if !grouped {
                ext.raw.as_object_mut().unwrap().remove("connections");
            }
            let BlockData::Extension(other) = &mut doc.blocks[1].data else {
                panic!()
            };
            other.raw["actionUrl"] = "https://name:password@example.org/".into();
            let bytes = crate::write_docx(&doc).unwrap();
            let xml = extract(&bytes);
            assert_eq!(xml.matches("<a:hlinkClick ").count(), 1);
            let html = oo_document::export::export_html(&doc, "test");
            assert!(
                html.contains("https://example.org/guide?a=1&amp;b=2")
                    && !html.contains("password")
            );
            let imported = crate::parse_docx(&bytes, "test").unwrap();
            assert_eq!(
                raw(&imported.blocks[0]).unwrap()["actionUrl"],
                "https://example.org/guide?a=1&b=2"
            );
            assert!(raw(&imported.blocks[1]).unwrap()["actionUrl"].is_null());
        }
    }
    #[test]
    fn independent_carriers_preserve_references_without_reviving_deleted_native_edges() {
        let mut model = fixture(false);
        let BlockData::Extension(ext) = &mut model.blocks[1].data else {
            panic!()
        };
        ext.raw["wrapSide"] = "left".into();
        let bytes = crate::write_docx_with_report(&model, &[]).unwrap();
        assert!(!extract(&bytes.bytes).contains("wpg:wgp"));
        let imported = crate::parse_docx(&bytes.bytes, "test").unwrap();
        assert!(bytes
            .loss_report
            .unsupported
            .iter()
            .any(|loss| loss.capability == "shapeConnector"));
        let BlockData::Extension(first) = &imported.blocks[0].data else {
            panic!()
        };
        assert_eq!(first.raw["connections"][0]["target"], imported.root[1]);
    }
    #[test]
    fn stale_group_and_wrong_source_do_not_capture_another_shape() {
        let mut doc = fixture(true);
        let BlockData::Extension(ext) = &mut doc.blocks[0].data else {
            panic!()
        };
        ext.raw["groupMembers"] = json!(["one", "missing"]);
        ext.raw["connections"][0]["source"] = "other".into();
        let bytes = crate::write_docx(&doc).unwrap();
        let xml = extract(&bytes);
        assert!(!xml.contains("<wpg:wgp"));
        assert_eq!(xml.matches("<wp:inline ").count(), 2);
        let read = crate::parse_docx(&bytes, "test").unwrap();
        assert_eq!(read.references.bookmarks[0].block_id, read.root[1]);
    }
}
