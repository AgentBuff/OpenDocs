//! Mind maps use the scene's ordered child edges. No second graph or persistent
//! connector coordinates: a branch always follows the endpoints of its nodes.
use super::{WhiteboardCommand as Command, WhiteboardEngineError as Error};
use oo_schema::{SceneElement, Transform, WhiteboardModel};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum TopicPlacement {
    Root { x: f32, y: f32 },
    Child { anchor: String },
    Sibling { anchor: String },
}

const WIDTH: f32 = 160.;
const HEIGHT: f32 = 48.;
const GAP: f32 = 24.;

fn locked(el: &SceneElement) -> bool {
    el.attrs
        .get("locked")
        .and_then(|v| v.as_bool())
        .unwrap_or(false)
}

pub(super) fn insert(
    model: &WhiteboardModel,
    id: String,
    placement: TopicPlacement,
) -> Result<Vec<Command>, Error> {
    let mut commands = Vec::new();
    let mut bounds = Transform {
        width: WIDTH,
        height: HEIGHT,
        ..Default::default()
    };
    let mut root = true;
    match placement {
        TopicPlacement::Root { x, y } => {
            bounds.x = x - WIDTH / 2.;
            bounds.y = y - HEIGHT / 2.;
        }
        TopicPlacement::Child { ref anchor } | TopicPlacement::Sibling { ref anchor } => {
            let child = matches!(placement, TopicPlacement::Child { .. });
            let topics: HashMap<_, _> = model
                .elements
                .iter()
                .filter(|el| el.type_id == "whiteboard.topic")
                .map(|el| (el.id.as_str(), el))
                .collect();
            let parents: HashMap<_, _> = topics
                .values()
                .flat_map(|&el| el.children.iter().map(move |k| (k.as_str(), el)))
                .collect();
            let current = *topics
                .get(anchor.as_str())
                .filter(|el| !locked(el))
                .ok_or_else(|| Error::InvalidTopic(anchor.clone()))?;
            let parent = if child {
                Some(current)
            } else {
                parents.get(anchor.as_str()).copied()
            };
            if let Some(parent) = parent {
                if locked(parent) {
                    return Err(Error::InvalidTopic(parent.id.clone()));
                }
                root = false;
                let mut children = parent.children.clone();
                let index = if child {
                    children.len()
                } else {
                    children
                        .iter()
                        .position(|k| k == anchor)
                        .ok_or_else(|| Error::InvalidTopic(anchor.clone()))?
                        + 1
                };
                children.insert(index, id.clone());
                commands.push(Command::UpdateElement {
                    element_id: parent.id.clone(),
                    type_id: None,
                    transform: None,
                    attrs: None,
                    children: Some(children),
                });
            }
            let t = &current.transform;
            bounds.x = if child { t.x + t.width + 52. } else { t.x };
            bounds.y = if child {
                t.y + (t.height - HEIGHT) / 2.
            } else {
                t.y + t.height + GAP
            };

            // Reserve the subtree's vertical span. A sibling follows the last
            // descendant, even if the anchor has several levels of children.
            let mut seen = HashSet::new();
            let mut stack = vec![current];
            while let Some(el) = stack.pop() {
                if !seen.insert(el.id.as_str()) {
                    return Err(Error::Cycle(el.id.clone()));
                }
                if el.id != current.id {
                    bounds.y = bounds.y.max(el.transform.y + el.transform.height + GAP);
                }
                for k in &el.children {
                    stack.push(
                        *topics
                            .get(k.as_str())
                            .ok_or_else(|| Error::InvalidTopic(k.clone()))?,
                    );
                }
            }

            // When inserting between existing branches, make space in the
            // following branches of this tree only. Never move another root.
            let mut following = Vec::new();
            let mut branch = current;
            while let Some(&owner) = parents.get(branch.id.as_str()) {
                if !seen.insert(owner.id.as_str()) {
                    return Err(Error::Cycle(owner.id.clone()));
                }
                for key in owner
                    .children
                    .iter()
                    .skip_while(|key| **key != branch.id)
                    .skip(1)
                {
                    stack.push(
                        *topics
                            .get(key.as_str())
                            .ok_or_else(|| Error::InvalidTopic(key.clone()))?,
                    );
                }
                branch = owner;
            }
            while let Some(el) = stack.pop() {
                if !seen.insert(el.id.as_str()) {
                    return Err(Error::Cycle(el.id.clone()));
                }
                following.push(el);
                for key in &el.children {
                    stack.push(
                        *topics
                            .get(key.as_str())
                            .ok_or_else(|| Error::InvalidTopic(key.clone()))?,
                    );
                }
            }
            // A pinned later branch keeps its position. Use the next free slot
            // instead of rejecting an insertion into an unrelated branch.
            if following.iter().any(|el| locked(el)) {
                following.clear();
            }
            let movable: HashSet<_> = following.iter().map(|el| el.id.as_str()).collect();
            let mut occupied: Vec<_> = topics
                .values()
                .filter(|el| {
                    let t = &el.transform;
                    !movable.contains(el.id.as_str())
                        && t.x < bounds.x + WIDTH
                        && t.x + t.width > bounds.x
                })
                .map(|el| &el.transform)
                .collect();
            occupied.sort_by(|a, b| a.y.total_cmp(&b.y));
            for other in occupied {
                if other.y >= bounds.y + HEIGHT + GAP {
                    break;
                }
                bounds.y = bounds.y.max(other.y + other.height + GAP);
            }
            let start = following
                .iter()
                .map(|el| el.transform.y)
                .fold(f32::INFINITY, f32::min);
            let dy = bounds.y + HEIGHT + GAP - start;
            if dy > 0. {
                for el in following {
                    commands.push(Command::UpdateElement {
                        element_id: el.id.clone(),
                        type_id: None,
                        attrs: None,
                        children: None,
                        transform: Some(Transform {
                            y: el.transform.y + dy,
                            ..el.transform.clone()
                        }),
                    });
                }
            }
        }
    }
    let text = if root { "中心主题" } else { "分支主题" };
    let element = SceneElement {
        id,
        type_id: "whiteboard.topic".into(),
        transform: bounds,
        attrs: [("text".into(), text.into())].into_iter().collect(),
        children: vec![],
    };
    // Add before linking so the inverse unlinks the new node before removing it.
    commands.insert(
        0,
        Command::AddElement {
            element,
            index: model.elements.len(),
        },
    );
    Ok(commands)
}

#[cfg(test)]
mod tests {
    use super::{TopicPlacement::*, *};
    use crate::{export, WhiteboardCommandBatch, WhiteboardEngine};

    fn add(id: &str, placement: TopicPlacement) -> Command {
        Command::InsertTopic {
            element_id: id.into(),
            placement,
        }
    }
    fn run(
        engine: &mut WhiteboardEngine,
        commands: Vec<Command>,
    ) -> Result<crate::WhiteboardChangeSet, Error> {
        engine.execute(WhiteboardCommandBatch {
            base_revision: engine.revision(),
            commands,
        })
    }

    #[test]
    fn nested_branches_reflow_without_moving_an_independent_root_and_replay_exactly() {
        let mut engine = WhiteboardEngine::new(WhiteboardModel::default(), 0).unwrap();
        run(
            &mut engine,
            vec![
                add("r", Root { x: 100., y: 100. }),
                add("b", Child { anchor: "r".into() }),
                add("c", Sibling { anchor: "b".into() }),
                add("other", Sibling { anchor: "r".into() }),
            ],
        )
        .unwrap();
        let before = engine.model().clone();
        assert_eq!(before.elements[0].children, ["b", "c"]);
        let change = run(
            &mut engine,
            vec![
                add("middle", Sibling { anchor: "b".into() }),
                add("leaf", Child { anchor: "b".into() }),
                add(
                    "leaf2",
                    Sibling {
                        anchor: "leaf".into(),
                    },
                ),
            ],
        )
        .unwrap();
        assert!(change.invalidation.structure_changed);
        let after = engine.model().clone();
        assert_eq!(after.elements[0].children, ["b", "middle", "c"]);
        assert_eq!(after.elements[1].children, ["leaf", "leaf2"]);
        assert_eq!(after.elements[3], before.elements[3]);
        assert!(after.elements[6].transform.y < after.elements[4].transform.y);
        assert!(after.elements[4].transform.y < after.elements[2].transform.y);
        assert_eq!(
            export::export_svg(&after, "")
                .matches("wb-topic-edge")
                .count(),
            5
        );
        engine.undo(2).unwrap();
        assert_eq!(engine.model(), &before);
        engine.redo(3).unwrap();
        assert_eq!(engine.model(), &after);
        let changes = run(
            &mut engine,
            vec![Command::DeleteElement {
                element_id: "b".into(),
            }],
        )
        .unwrap();
        assert!(changes
            .invalidation
            .changed_entities
            .iter()
            .any(|entity| entity.entity_id == "r"));
        assert_eq!(engine.model().elements.len(), 4);
        engine.undo(5).unwrap();
        assert_eq!(engine.model(), &after);
    }

    #[test]
    fn insertion_avoids_pinned_neighbors_and_export_joins_node_sides() {
        let mut engine = WhiteboardEngine::new(WhiteboardModel::default(), 0).unwrap();
        run(
            &mut engine,
            vec![
                add("r", Root { x: 100., y: 100. }),
                add("one", Child { anchor: "r".into() }),
                add("pin", Child { anchor: "r".into() }),
                Command::UpdateElement {
                    element_id: "pin".into(),
                    type_id: None,
                    transform: None,
                    children: None,
                    attrs: Some(
                        [
                            ("locked".into(), true.into()),
                            ("text".into(), "固定".into()),
                        ]
                        .into_iter()
                        .collect(),
                    ),
                },
            ],
        )
        .unwrap();
        let pinned = engine.model().elements[2].clone();
        run(
            &mut engine,
            vec![add(
                "middle",
                Sibling {
                    anchor: "one".into(),
                },
            )],
        )
        .unwrap();
        assert_eq!(engine.model().elements[2], pinned);
        assert!(
            engine.model().elements[3].transform.y >= pinned.transform.y + pinned.transform.height
        );
        assert!(export::export_svg(engine.model(), "")
            .contains("M180.0 100.0 C206.0 100.0 206.0 100.0 232.0 100.0"));
    }

    #[test]
    fn locked_or_missing_anchor_rolls_back_full_batch_and_rejects_mixed_trees() {
        let mut engine = WhiteboardEngine::new(WhiteboardModel::default(), 0).unwrap();
        run(&mut engine, vec![add("r", Root { x: 0., y: 0. })]).unwrap();
        let before = engine.model().clone();
        for cmd in [
            Command::UpdateElement {
                element_id: "r".into(),
                type_id: None,
                transform: None,
                children: None,
                attrs: Some(
                    [
                        ("locked".into(), true.into()),
                        ("text".into(), "标题".into()),
                    ]
                    .into_iter()
                    .collect(),
                ),
            },
            Command::DeleteElement {
                element_id: "r".into(),
            },
        ] {
            assert!(run(
                &mut engine,
                vec![cmd, add("bad", Child { anchor: "r".into() })]
            )
            .is_err());
            assert_eq!(engine.model(), &before);
            assert_eq!(engine.revision(), 1);
        }
        let mut invalid = before.clone();
        invalid.elements[0].children.push("image".into());
        invalid.elements.push(SceneElement {
            id: "image".into(),
            type_id: "whiteboard.image".into(),
            ..Default::default()
        });
        assert!(invalid.validate().is_err());
        invalid.elements[0].children.clear();
        invalid.elements[1].children.push("r".into());
        assert!(invalid.validate().is_err());
        let mut malformed = before;
        malformed.elements[0].attrs.insert("text".into(), 5.into());
        assert!(malformed.validate().is_err());
    }
}
