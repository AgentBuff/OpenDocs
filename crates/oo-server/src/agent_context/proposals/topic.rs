//! Studio supplies only text. The reservation identifies the parent and the
//! graph supplies the existing text, styles, sibling order and collapse state.
use super::*;
use oo_mindmap::MindmapCommand;
use oo_schema::RichText;

#[derive(Clone, Serialize, Deserialize, PartialEq)]
#[serde(untagged, deny_unknown_fields)]
pub(crate) enum Change {
    Rename { rename: String },
    Expand { children: Vec<String> },
}

fn check_title(value: &str) -> Result<(), AppError> {
    if value.is_empty()
        || value.trim() != value
        || value.chars().count() > 160
        || value.chars().any(char::is_control)
    {
        return Err(AppError::BadRequest(
            "主题须为 1 至 160 个字符的单行文字，首尾不能有空格".into(),
        ));
    }
    Ok(())
}

pub(super) fn prepare(
    payload: &ArtifactPayload,
    id: &str,
    change: &Change,
) -> Result<(Value, Vec<MindmapCommand>), AppError> {
    let ArtifactPayload::Mindmap(model) = payload else {
        return Err(AppError::Forbidden);
    };
    let node = model
        .nodes
        .iter()
        .find(|n| n.id == id)
        .ok_or_else(|| AppError::BadRequest("原主题不存在，请重新选择".into()))?;
    let title = node
        .content
        .as_ref()
        .map_or("", |content| content.text.as_str());
    let mut commands = Vec::new();
    let mut preview = json!({"nodeId":id,"before":title});
    match change {
        Change::Rename { rename } => {
            check_title(rename)?;
            if rename == title {
                return Err(AppError::BadRequest("主题内容没有变化".into()));
            }
            let mut runs = node
                .content
                .as_ref()
                .map(|c| c.runs.clone())
                .unwrap_or_default();
            if runs.len() > 1 {
                return Err(AppError::BadRequest(
                    "主题包含多段格式，请在脑图中手动修改".into(),
                ));
            }
            if let Some(run) = runs.first_mut() {
                run.end = rename.chars().count();
            }
            preview["after"] = json!(rename);
            commands.push(MindmapCommand::ReplaceNodeText {
                node_id: id.into(),
                content: Some(RichText {
                    text: rename.clone(),
                    runs,
                }),
            });
        }
        Change::Expand { children } => {
            if !(1..=8).contains(&children.len()) {
                return Err(AppError::BadRequest("一次可追加 1 至 8 个子主题".into()));
            }
            let existing = model
                .nodes
                .iter()
                .filter(|n| n.parent_id.as_deref() == Some(id));
            let start = existing.clone().count();
            let mut seen: std::collections::HashSet<&str> = existing
                .filter_map(|n| n.content.as_ref().map(|c| c.text.trim()))
                .collect();
            if node.collapsed {
                commands.push(MindmapCommand::SetNodeCollapsed {
                    node_id: id.into(),
                    collapsed: false,
                });
            }
            for (offset, text) in children.iter().enumerate() {
                check_title(text)?;
                if !seen.insert(text) {
                    return Err(AppError::BadRequest(
                        "子主题与现有或待添加的主题重名".into(),
                    ));
                }
                commands.push(MindmapCommand::AddNode {
                    node_id: Uuid::new_v4().to_string(),
                    parent_id: Some(id.into()),
                    index: start + offset,
                    content: Some(RichText {
                        text: text.clone(),
                        runs: vec![],
                    }),
                    attrs: Default::default(),
                });
            }
            preview["children"] = json!(children);
            preview["expand"] = json!(node.collapsed);
        }
    }
    Ok((preview, commands))
}
