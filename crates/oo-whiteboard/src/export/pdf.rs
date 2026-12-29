//! Project the immutable board to one physical PDF sheet per diagram page.
use super::{is_page, render_svg, WhiteboardModel};
use pdf_writer::{Content, Finish, Name, Pdf, Rect, Ref};
use std::collections::HashMap;

pub fn export_pdf(
    model: &WhiteboardModel,
    title: &str,
    images: &HashMap<String, String>,
    selected: Option<&str>,
) -> Result<Vec<u8>, String> {
    let mut pages: Vec<_> = model
        .elements
        .iter()
        .filter(|el| is_page(el) && selected.is_none_or(|id| el.id == id))
        .map(Some)
        .collect();
    if pages.is_empty() {
        if selected.is_some() {
            return Err("找不到流程图页面".into());
        }
        pages.push(None);
    }
    if pages.len() > 64 {
        return Err("一次最多导出 64 页，请分开导出".into());
    }
    let mut options = svg2pdf::usvg::Options::default();
    options.image_href_resolver.resolve_string = Box::new(|_, _| None);
    options.fontdb_mut().load_system_fonts();
    let mut next = Ref::new(1);
    let mut pdf = Pdf::new();
    let catalog = next.bump();
    let tree_id = next.bump();
    let ids: Vec<_> = pages.iter().map(|_| next.bump()).collect();
    pdf.catalog(catalog).pages(tree_id);
    pdf.pages(tree_id)
        .kids(ids.iter().copied())
        .count(ids.len() as i32);
    let name = Name(b"Drawing");
    let mut total = 0;
    for (frame, page_id) in pages.into_iter().zip(ids) {
        let svg = render_svg(model, title, images, frame);
        total += svg.len();
        if total > 128 * 1024 * 1024 {
            return Err("页面内容过大，请分开导出".into());
        }
        let tree = svg2pdf::usvg::Tree::from_str(&svg, &options).map_err(|_| "无法读取页面图形")?;
        let (width, height) = (tree.size().width(), tree.size().height());
        let scale = (72f32 / 96.).min(14400. / width.max(height));
        let (w, h) = (width * scale, height * scale);
        let (chunk, root) = svg2pdf::to_chunk(
            &tree,
            svg2pdf::ConversionOptions {
                embed_text: true,
                ..Default::default()
            },
        )
        .map_err(|_| "无法转换页面图形")?;
        let mut map = HashMap::new();
        let chunk = chunk.renumber(|old| *map.entry(old).or_insert_with(|| next.bump()));
        let object = *map.get(&root).ok_or("页面对象缺失")?;
        let stream = next.bump();
        let mut page = pdf.page(page_id);
        page.media_box(Rect::new(0., 0., w, h))
            .parent(tree_id)
            .contents(stream);
        page.resources().x_objects().pair(name, object);
        page.finish();
        let mut content = Content::new();
        content
            .save_state()
            .transform([w, 0., 0., h, 0., 0.])
            .x_object(name)
            .restore_state();
        pdf.stream(stream, &content.finish());
        pdf.extend(&chunk);
    }
    let bytes = pdf.finish();
    if bytes.len() > 64 * 1024 * 1024 {
        return Err("PDF 超过 64 MiB，请分开导出".into());
    }
    Ok(bytes)
}
