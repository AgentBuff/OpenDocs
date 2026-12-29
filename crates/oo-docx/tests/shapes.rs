use oo_document::shape::presets;
use oo_docx::{parse_docx, write_docx_with_report};
use oo_schema::{BlockData, BlockExtension, DocumentBlock, DocumentBlockKind, DocumentModel};
use serde_json::{json, Value};
use std::io::{Cursor, Read};

fn document(shapes: impl IntoIterator<Item = Value>) -> DocumentModel {
    let mut doc = DocumentModel::default();
    for (i, raw) in shapes.into_iter().enumerate() {
        let id = format!("shape-{i}");
        doc.root.push(id.clone());
        doc.blocks.push(DocumentBlock {
            id,
            kind: DocumentBlockKind::Extension {
                type_id: "oo.shape".into(),
            },
            presentation: Default::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Extension(BlockExtension {
                type_id: "oo.shape".into(),
                raw,
            }),
        });
    }
    doc
}

#[test]
fn all_shapes_roundtrip_as_editable_drawingml_without_carrier_paragraphs() {
    let doc = document(presets().iter().enumerate().map(|(i, p)| {
        json!({
            "shapeKind":p.id, "label":format!("{} <&> #{}",p.name,i),
            "width":203+i, "height":125+i, "weight":([1,2,3,4,6][i%5]),
            "align":(["left","right","center"][i%3]), "angle":90*(i%4),
            "flipX":i%2==0, "flipY":i%5==1, "dashed":i%3==1, "noFill":i%7==0,
            "ink":"#263456","stroke":"#c01008","fill":"#abcdef"
        })
    }));
    doc.validate().unwrap();
    let out = write_docx_with_report(&doc, &[]).unwrap();
    assert!(out.loss_report.is_empty(), "{:?}", out.loss_report);
    let mut archive = zip::ZipArchive::new(Cursor::new(&out.bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    assert_eq!(xml.matches("<wps:wsp ").count(), 171);
    assert_eq!(xml.matches("<a:custGeom>").count(), 171);
    assert!(xml.contains("<a:cubicBezTo>"));
    assert!(xml.contains("fill=\"none\""));
    assert!(!xml.contains("〔图形："));
    let imported = parse_docx(&out.bytes, "restored").unwrap();
    imported.validate().unwrap();
    assert_eq!(imported.root.len(), 171);
    assert_eq!(imported.blocks.len(), 171);
    for (original, reopened) in doc.blocks.iter().zip(&imported.blocks) {
        assert_eq!(original.data, reopened.data, "{}", original.id);
    }
}

#[test]
fn standalone_html_uses_geometry_and_never_treats_shape_data_as_markup() {
    let doc = document([
        json!({"shapeKind":"heart","label":"</text><script>alert(1)</script>","fill":"url(https://example.invalid)","width":218,"height":170,"angle":90,"dashed":true,"flipY":true,"weight":3,"stroke":"#db2777","path":"fake-path"}),
    ]);
    let html = oo_document::export::export_html(&doc, "形状");
    for expected in [
        "data-shape=\"heart\"",
        "viewBox=\"0 0 170 218\"",
        "stroke-dasharray=\"9 6\"",
        "scale(2.12 -1.64)",
        "rotate(90)",
        "#db2777",
        "&lt;script&gt;",
    ] {
        assert!(html.contains(expected), "{expected}");
    }
    for invalid in ["fake-path", "example.invalid", "<script>"] {
        assert!(!html.contains(invalid), "{invalid}");
    }
}

#[test]
fn editable_boxes_retain_lines_writing_direction_and_placement() {
    let doc=document([false,true].map(|vertical|json!({
        "shapeKind":"rectangle","textBox":true,"vertical":vertical,"bold":true,"italic":vertical,
        "label":"一、评审 <A&B>\n\n  附件\t12\n", "fontPx":21,"textAlign":"right",
        "ink":"#253456","stroke":"#ef2200","fill":"#ffedf2","noFill":vertical,
        "weight":3,"dashed":true,"noStroke":false,"width":274,"height":180,
        "align":"left","offsetX":67,"offsetY":21,"angle":0,"flipX":false,"flipY":false
    })));
    let out = write_docx_with_report(&doc, &[]).unwrap();
    assert!(out.loss_report.is_empty());
    let mut xml = String::new();
    zip::ZipArchive::new(Cursor::new(&out.bytes))
        .unwrap()
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    assert_eq!(xml.matches("txBox=\"1\"").count(), 2);
    assert!(xml.contains("vert=\"vert\""));
    assert!(xml.contains(r#"w:eastAsia="SimSun""#));
    assert!(xml.contains(r#"w:eastAsia="zh-CN""#));
    assert!(xml.contains("w:before=\"315\""));
    assert!(xml.contains("w:left=\"1005\""));
    let imported = parse_docx(&out.bytes, "boxes").unwrap();
    assert_eq!(imported.blocks.len(), 2);
    for (a, b) in doc.blocks.iter().zip(imported.blocks) {
        assert_eq!(a.data, b.data);
    }
    let html = oo_document::export::export_html(&doc, "文本框");
    assert!(html.contains("writing-mode:vertical-rl"));
    assert!(html.contains("padding-top:21px"));
    assert!(html.contains("&lt;A&amp;B&gt;"));
}

#[test]
fn shape_placement_and_borderless_boxes_roundtrip() {
    let doc = document([
        json!({"shapeKind":"heart","offsetX":56,"offsetY":62,"align":"left"}),
        json!({"shapeKind":"rectangle","textBox":true,"noStroke":true,"label":"再见","noFill":true}),
    ]);
    let out = write_docx_with_report(&doc, &[]).unwrap();
    let restored = parse_docx(&out.bytes, "test").unwrap();
    let raw = |n: usize| match &restored.blocks[n].data {
        BlockData::Extension(ext) => &ext.raw,
        _ => panic!(),
    };
    assert_eq!(raw(0)["offsetX"], 56);
    assert_eq!(raw(0)["offsetY"], 62);
    assert_eq!(raw(1)["noStroke"], true);
    assert_eq!(raw(1)["noFill"], true);
}

#[test]
fn square_wrap_projects_anchored_drawings_and_survives_import() {
    let doc = document([
        json!({"shapeKind":"rectangle","textBox":true,"wrapSide":"left","offsetX":34,"offsetY":85,"label":"左侧"}),
        json!({"shapeKind":"heart","wrapSide":"right","label":"右侧"}),
        json!({"shapeKind":"rectangle","wrapSide":"left;color:red"}),
    ]);
    let out = write_docx_with_report(&doc, &[]).unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(&out.bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    assert_eq!(xml.matches("<wp:anchor ").count(), 2);
    assert_eq!(xml.matches("<wp:inline ").count(), 1);
    for side in ["left", "right"] {
        assert!(xml.contains(&format!(r#"<wp:wrapSquare wrapText="{side}"/>"#)));
        assert!(xml.contains(&format!("<wp:align>{side}</wp:align>")));
    }
    let restored = parse_docx(&out.bytes, "test").unwrap();
    for (block, side) in restored
        .blocks
        .iter()
        .zip([Some("left"), Some("right"), None])
    {
        let BlockData::Extension(ext) = &block.data else {
            panic!()
        };
        assert_eq!(ext.raw["wrapSide"].as_str(), side);
        assert!(ext.raw.get("offsetX").is_none() && ext.raw.get("offsetY").is_none());
    }
    let html = oo_document::export::export_html(&doc, "环绕");
    assert!(html.contains("float:left;") && html.contains("float:right;"));
    assert!(!html.contains("left;color:red"));
}

#[test]
fn editable_word_art_uses_native_warp_and_escapes_untrusted_content() {
    let presets: Vec<Value> =
        serde_json::from_str(include_str!("../../../shared/document-word-art.json")).unwrap();
    let mut boxes=presets.iter().map(|p|json!({"shapeKind":"rectangle","textBox":true,"label":"示例 <A&B>\n👩‍💻","fontPx":32,"textWarp":p["id"],"height":170,"width":380,"noStroke":true,"noFill":true})).collect::<Vec<_>>();
    boxes
        .push(json!({"shapeKind":"rectangle","textBox":true,"label":"bad","textWarp":"XXBAD\"/>"}));
    let doc = document(boxes);
    let out = write_docx_with_report(&doc, &[]).unwrap();
    let mut xml = String::new();
    zip::ZipArchive::new(Cursor::new(&out.bytes))
        .unwrap()
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    assert_eq!(xml.matches("<a:prstTxWarp ").count(), 34);
    assert_eq!(xml.matches("</a:prstGeom><a:noFill/>").count(), 34);
    assert!(!xml.contains("XXBAD"));
    let read = parse_docx(&out.bytes, "art").unwrap();
    assert_eq!(read.blocks.len(), 35);
    for (i, block) in read.blocks.iter().enumerate() {
        let BlockData::Extension(ext) = &block.data else {
            panic!()
        };
        if i == 34 {
            assert!(ext.raw.get("textWarp").is_none());
            continue;
        }
        assert_eq!(ext.raw["textWarp"], presets[i]["id"]);
        assert_eq!(ext.raw["noFill"], true);
        assert_eq!(ext.raw["label"], "示例 <A&B>\n👩‍💻");
    }
    let html = oo_document::export::export_html(&doc, "艺术字");
    assert_eq!(html.matches("data-text-warp=").count(), 33);
    assert!(!html.contains("XXBAD"));
    assert!(html.contains("&lt;A&amp;B&gt;"));
}

#[test]
fn floating_objects_preserve_negative_positions_layer_order_and_reference_axes() {
    let a = json!({"x":-14,"y":46,"order":510,"behind":true,"relativeH":"margin","relativeV":"paragraph"});
    let b = json!({"x":0,"y":113,"order":123457,"behind":false,"relativeH":"page","relativeV":"page","alignH":"center"});
    let doc = document([
        json!({"shapeKind":"rectangle","textBox":true,"label":"背景","floating":a}),
        json!({"shapeKind":"heart","label":"上层","floating":b}),
    ]);
    let bytes = write_docx_with_report(&doc, &[]).unwrap().bytes;
    let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    assert_eq!(xml.matches("<wp:anchor ").count(), 2);
    assert_eq!(xml.matches("<wp:wrapNone/>").count(), 2);
    assert!(xml.contains(r#"relativeHeight="510" behindDoc="1""#));
    assert!(xml.contains("<wp:posOffset>-133350</wp:posOffset>"));
    assert!(xml.contains(r#"<wp:positionH relativeFrom="page"><wp:align>center</wp:align>"#));
    let parsed = parse_docx(&bytes, "float").unwrap();
    assert_eq!(parsed.blocks.len(), 2);
    for (item, expected) in parsed.blocks.iter().zip([a, b]) {
        let BlockData::Extension(ext) = &item.data else {
            panic!()
        };
        assert_eq!(ext.raw["floating"], expected);
    }
    let html = oo_document::export::export_html(&doc, "图层");
    assert!(html.contains("left:-14px;top:46px;z-index:-"));
}

#[test]
fn floating_fields_are_bounded_and_untrusted_anchor_names_are_not_markup() {
    let doc = document([
        json!({"shapeKind":"rectangle","floating":{"relativeH":"page\"><unsafe/>","relativeV":"</unsafe>","alignH":"right\">","x":-1000000,"y":99999999999_i64,"order":4294967295_u32}}),
    ]);
    let bytes = write_docx_with_report(&doc, &[]).unwrap().bytes;
    let parsed = parse_docx(&bytes, "float").unwrap();
    let BlockData::Extension(ext) = &parsed.blocks[0].data else {
        panic!()
    };
    assert_eq!(
        ext.raw["floating"],
        json!({"relativeH":"column","relativeV":"paragraph","behind":false,"x":-8192,"y":8192,"order":4294967295_u32})
    );
}
