//! The nodes of `p:timing` that play media shapes: `p:video` and `p:audio`, the sequence a click
//! on the shape toggles, and the main sequence effect that starts it with the slide.

use std::collections::HashMap;

use crate::timing::EffectTarget;
use crate::xml::{XmlElement, XmlNode};
use crate::{MediaFileKind, MediaPlayback};

/// How a written slide plays one media shape; its earlier playback nodes are dropped.
#[derive(Clone, Debug, PartialEq)]
pub struct MediaTimingWrite {
    pub target: EffectTarget,
    pub kind: MediaFileKind,
    /// Starts with the slide instead of on a click on the shape.
    pub auto_play: bool,
    pub loops: bool,
    pub hide_when_stopped: bool,
    /// Fraction of full volume.
    pub volume: f64,
    pub muted: bool,
    /// How long the media plays, for the effect that starts it.
    pub duration_ms: Option<f64>,
}

fn time_node(par: &XmlElement) -> Option<&XmlElement> {
    par.child("cTn")
}

fn child_nodes(node: &XmlElement) -> impl Iterator<Item = &XmlElement> {
    node.child("childTnLst")
        .into_iter()
        .flat_map(|list| list.child_elements())
}

fn root_node(timing: &XmlElement) -> Option<&XmlElement> {
    time_node(timing.child("tnLst")?.child("par")?)
}

fn targets(element: &XmlElement) -> Vec<u32> {
    element
        .descendants_named("spTgt")
        .into_iter()
        .filter_map(|target| target.attribute("spid")?.trim().parse().ok())
        .collect()
}

fn is_media_call(node: &XmlElement) -> bool {
    node.attribute("presetClass") == Some("mediacall")
}

/// How the slide's timing plays each media shape, by the shapes its `p:cMediaNode`s name.
pub(crate) fn parse_media_playback(root: &XmlElement) -> Vec<MediaPlayback> {
    let Some(timing) = root.child("timing") else {
        return Vec::new();
    };
    let Some(tree) = root_node(timing) else {
        return Vec::new();
    };
    let main = child_nodes(tree)
        .filter(|node| node.local_name() == "seq")
        .filter_map(time_node)
        .find(|node| node.attribute("nodeType") == Some("mainSeq"));
    let automatic: Vec<u32> = main
        .map(|main| {
            main.descendants_named("cTn")
                .into_iter()
                .filter(|node| {
                    is_media_call(node)
                        && matches!(
                            node.attribute("nodeType"),
                            Some("afterEffect" | "withEffect")
                        )
                        && node.descendants_named("cmd").iter().any(|cmd| {
                            cmd.attribute("cmd")
                                .is_some_and(|cmd| cmd.starts_with("playFrom"))
                        })
                })
                .flat_map(targets)
                .collect()
        })
        .unwrap_or_default();
    let mut found = Vec::new();
    for node in child_nodes(tree).filter(|node| matches!(node.local_name(), "video" | "audio")) {
        let Some(media) = node.child("cMediaNode") else {
            continue;
        };
        let Some(&shape_id) = targets(media).first() else {
            continue;
        };
        let volume = media
            .attribute("vol")
            .and_then(|value| value.trim().parse::<f64>().ok())
            .filter(|value| value.is_finite())
            .map_or(1.0, |value| (value / 100_000.0).clamp(0.0, 1.0));
        let flag = |name: &str| matches!(media.attribute(name), Some("1" | "true"));
        found.push(MediaPlayback {
            shape_id,
            volume,
            muted: flag("mute"),
            loops: media
                .child("cTn")
                .is_some_and(|node| node.attribute("repeatCount") == Some("indefinite")),
            hide_when_stopped: matches!(media.attribute("showWhenStopped"), Some("0" | "false")),
            auto_play: automatic.contains(&shape_id),
        });
    }
    found
}

fn element(prefix: &str, local: &str) -> XmlElement {
    XmlElement::new(if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{prefix}:{local}")
    })
}

fn condition(p: &str, delay: &str) -> XmlElement {
    element(p, "cond").with_attribute("delay", delay)
}

fn shape_target(p: &str, spid: u32) -> XmlElement {
    element(p, "tgtEl").with_child(element(p, "spTgt").with_attribute("spid", spid.to_string()))
}

fn conditions(p: &str, items: Vec<XmlElement>) -> XmlElement {
    let mut list = element(p, "stCondLst");
    for item in items {
        list = list.with_child(item);
    }
    list
}

fn children(p: &str, items: Vec<XmlElement>) -> XmlElement {
    let mut list = element(p, "childTnLst");
    for item in items {
        list = list.with_child(item);
    }
    list
}

/// `p:par` holding `node` under a `p:cTn` with `attributes` and the conditions given.
fn par(
    p: &str,
    attributes: &[(&str, &str)],
    start: Vec<XmlElement>,
    inner: Vec<XmlElement>,
) -> XmlElement {
    let mut node = element(p, "cTn");
    for (name, value) in attributes {
        node.set_attribute(*name, *value);
    }
    node = node.with_child(conditions(p, start));
    if !inner.is_empty() {
        node = node.with_child(children(p, inner));
    }
    element(p, "par").with_child(node)
}

fn media_call(
    p: &str,
    spid: u32,
    command: &str,
    duration: &str,
    node_type: &str,
    preset: &str,
) -> XmlElement {
    let call = element(p, "cmd")
        .with_attribute("type", "call")
        .with_attribute("cmd", command)
        .with_child(
            element(p, "cBhvr")
                .with_child(
                    element(p, "cTn")
                        .with_attribute("dur", duration)
                        .with_attribute("fill", "hold"),
                )
                .with_child(shape_target(p, spid)),
        );
    par(
        p,
        &[
            ("presetID", preset),
            ("presetClass", "mediacall"),
            ("presetSubtype", "0"),
            ("fill", "hold"),
            ("nodeType", node_type),
        ],
        vec![condition(p, "0")],
        vec![call],
    )
}

/// The click sequence PowerPoint gives a media shape: a click on it plays or pauses it.
fn toggle_sequence(p: &str, spid: u32) -> XmlElement {
    let click = |p: &str| {
        element(p, "cond")
            .with_attribute("evt", "onClick")
            .with_attribute("delay", "0")
            .with_child(shape_target(p, spid))
    };
    let inner = par(
        p,
        &[("fill", "hold")],
        vec![condition(p, "0")],
        vec![par(
            p,
            &[("fill", "hold")],
            vec![condition(p, "0")],
            vec![media_call(p, spid, "togglePause", "1", "clickEffect", "2")],
        )],
    );
    let node = element(p, "cTn")
        .with_attribute("restart", "whenNotActive")
        .with_attribute("fill", "hold")
        .with_attribute("evtFilter", "cancelBubble")
        .with_attribute("nodeType", "interactiveSeq")
        .with_child(conditions(p, vec![click(p)]))
        .with_child(
            element(p, "endSync")
                .with_attribute("evt", "end")
                .with_attribute("delay", "0")
                .with_child(element(p, "rtn").with_attribute("val", "all")),
        )
        .with_child(children(p, vec![inner]));
    element(p, "seq")
        .with_attribute("concurrent", "1")
        .with_attribute("nextAc", "seek")
        .with_child(node)
        .with_child(element(p, "nextCondLst").with_child(click(p)))
}

fn media_node(p: &str, write: &MediaTimingWrite, spid: u32) -> XmlElement {
    let mut node = element(p, "cTn")
        .with_attribute("fill", "hold")
        .with_attribute("display", "0");
    if write.loops {
        node.set_attribute("repeatCount", "indefinite");
    }
    node = node.with_child(conditions(p, vec![condition(p, "indefinite")]));
    let mut media = element(p, "cMediaNode").with_attribute(
        "vol",
        ((write.volume.clamp(0.0, 1.0) * 100_000.0).round() as u32).to_string(),
    );
    if write.muted {
        media.set_attribute("mute", "1");
    }
    if write.hide_when_stopped {
        media.set_attribute("showWhenStopped", "0");
    }
    media = media.with_child(node).with_child(shape_target(p, spid));
    element(
        p,
        match write.kind {
            MediaFileKind::Video => "video",
            MediaFileKind::Audio => "audio",
        },
    )
    .with_child(media)
}

fn node_children_mut(node: &mut XmlElement) -> Option<&mut Vec<XmlNode>> {
    node.child_mut("childTnLst").map(|list| &mut list.children)
}

/// Drops the main sequence effects that play `spid`, and click groups they leave empty.
fn drop_main_calls(main: &mut XmlElement, spid: u32) {
    let Some(clicks) = node_children_mut(main) else {
        return;
    };
    for click in clicks.iter_mut() {
        let XmlNode::Element(click) = click else {
            continue;
        };
        let Some(click_node) = click.child_mut("cTn") else {
            continue;
        };
        if let Some(groups) = node_children_mut(click_node) {
            for group in groups.iter_mut() {
                let XmlNode::Element(group) = group else {
                    continue;
                };
                if let Some(group_node) = group.child_mut("cTn")
                    && let Some(effects) = node_children_mut(group_node)
                {
                    effects.retain(|effect| match effect {
                        XmlNode::Element(effect) => !time_node(effect).is_some_and(|node| {
                            is_media_call(node) && targets(node).contains(&spid)
                        }),
                        XmlNode::Text(_) => true,
                    });
                }
            }
            groups.retain(|group| match group {
                XmlNode::Element(group) => {
                    time_node(group).is_some_and(|node| child_nodes(node).next().is_some())
                }
                XmlNode::Text(_) => true,
            });
        }
    }
    clicks.retain(|click| match click {
        XmlNode::Element(click) => {
            time_node(click).is_some_and(|node| child_nodes(node).next().is_some())
        }
        XmlNode::Text(_) => true,
    });
}

/// Gives every `p:cTn` a fresh id in document order and points `p:tn` references at them.
fn renumber(timing: &mut XmlElement) {
    fn assign(element: &mut XmlElement, next: &mut u32, renamed: &mut HashMap<String, String>) {
        if element.local_name() == "cTn" {
            let id = next.to_string();
            *next += 1;
            if let Some(old) = element.attribute("id") {
                renamed.insert(old.to_owned(), id.clone());
            }
            element.set_attribute("id", id);
        }
        for child in &mut element.children {
            if let XmlNode::Element(child) = child {
                assign(child, next, renamed);
            }
        }
    }
    fn point(element: &mut XmlElement, renamed: &HashMap<String, String>) {
        if element.local_name() == "tn"
            && let Some(id) = element
                .attribute("val")
                .and_then(|old| renamed.get(old))
                .cloned()
        {
            element.set_attribute("val", id);
        }
        for child in &mut element.children {
            if let XmlNode::Element(child) = child {
                point(child, renamed);
            }
        }
    }
    let mut renamed = HashMap::new();
    if let Some(list) = timing.child_mut("tnLst") {
        assign(list, &mut 1, &mut renamed);
        point(list, &renamed);
    }
}

fn position_after(root: &XmlElement, before: &[&str]) -> usize {
    root.children
        .iter()
        .rposition(|child| matches!(child, XmlNode::Element(child) if before.contains(&child.local_name())))
        .map_or(root.children.len(), |index| index + 1)
}

/// Writes each media shape's playback nodes into the slide's `p:timing`, creating it when the
/// slide has none, and drops the nodes that played it before.
pub(crate) fn patch_media_timing(
    root: &mut XmlElement,
    writes: &[MediaTimingWrite],
    prefix: &str,
    resolve: &dyn Fn(&[usize]) -> Option<u32>,
) {
    let resolved: Vec<(u32, &MediaTimingWrite)> = writes
        .iter()
        .filter_map(|write| {
            let spid = match &write.target {
                EffectTarget::Path(path) => resolve(path),
                EffectTarget::Source(id) => Some(*id),
                EffectTarget::None => None,
            }?;
            Some((spid, write))
        })
        .collect();
    if resolved.is_empty() {
        return;
    }
    let p = prefix;
    if root.child("timing").is_none() {
        let tree = element(p, "cTn")
            .with_attribute("id", "1")
            .with_attribute("dur", "indefinite")
            .with_attribute("restart", "never")
            .with_attribute("nodeType", "tmRoot")
            .with_child(element(p, "childTnLst"));
        let timing = element(p, "timing")
            .with_child(element(p, "tnLst").with_child(element(p, "par").with_child(tree)));
        let at = position_after(
            root,
            &["cSld", "clrMapOvr", "transition", "AlternateContent"],
        );
        root.children.insert(at, XmlNode::Element(timing));
    }
    let Some(timing) = root.child_mut("timing") else {
        return;
    };
    let Some(tree) = timing
        .child_mut("tnLst")
        .and_then(|list| list.child_mut("par"))
        .and_then(|par| par.child_mut("cTn"))
    else {
        return;
    };
    if tree.child("childTnLst").is_none() {
        tree.children
            .push(XmlNode::Element(element(p, "childTnLst")));
    }
    let main_id = tree
        .child("childTnLst")
        .into_iter()
        .flat_map(XmlElement::child_elements)
        .filter(|node| node.local_name() == "seq")
        .filter_map(time_node)
        .find(|node| node.attribute("nodeType") == Some("mainSeq"))
        .and_then(|node| node.attribute("id"))
        .map(str::to_owned);
    let Some(list) = tree.child_mut("childTnLst") else {
        return;
    };
    for (spid, _) in &resolved {
        list.children.retain(|child| {
            let XmlNode::Element(child) = child else {
                return true;
            };
            match child.local_name() {
                "video" | "audio" => !child
                    .child("cMediaNode")
                    .is_some_and(|media| targets(media).first() == Some(spid)),
                "seq" => !time_node(child).is_some_and(|node| {
                    node.attribute("nodeType") == Some("interactiveSeq")
                        && node
                            .child("stCondLst")
                            .is_some_and(|start| targets(start).contains(spid))
                        && node
                            .descendants_named("cTn")
                            .iter()
                            .any(|inner| is_media_call(inner))
                }),
                _ => true,
            }
        });
        for child in &mut list.children {
            if let XmlNode::Element(seq) = child
                && seq.local_name() == "seq"
                && let Some(node) = seq.child_mut("cTn")
                && node.attribute("nodeType") == Some("mainSeq")
            {
                drop_main_calls(node, *spid);
            }
        }
    }
    let mut automatic = Vec::new();
    for (spid, write) in &resolved {
        let last_seq = list
            .children
            .iter()
            .rposition(
                |child| matches!(child, XmlNode::Element(child) if child.local_name() == "seq"),
            )
            .map_or(0, |index| index + 1);
        list.children
            .insert(last_seq, XmlNode::Element(toggle_sequence(p, *spid)));
        list.children
            .push(XmlNode::Element(media_node(p, write, *spid)));
        if write.auto_play {
            automatic.push((*spid, *write));
        }
    }
    if !automatic.is_empty() {
        let has_main = list.children.iter().any(|child| {
            matches!(child, XmlNode::Element(seq) if seq.local_name() == "seq"
                && time_node(seq).is_some_and(|node| node.attribute("nodeType") == Some("mainSeq")))
        });
        if !has_main {
            let main = element(p, "seq")
                .with_attribute("concurrent", "1")
                .with_attribute("nextAc", "seek")
                .with_child(
                    element(p, "cTn")
                        .with_attribute("id", "main")
                        .with_attribute("dur", "indefinite")
                        .with_attribute("nodeType", "mainSeq")
                        .with_child(children(p, Vec::new())),
                )
                .with_child(
                    element(p, "prevCondLst").with_child(
                        element(p, "cond")
                            .with_attribute("evt", "onPrev")
                            .with_attribute("delay", "0")
                            .with_child(element(p, "tgtEl").with_child(element(p, "sldTgt"))),
                    ),
                )
                .with_child(
                    element(p, "nextCondLst").with_child(
                        element(p, "cond")
                            .with_attribute("evt", "onNext")
                            .with_attribute("delay", "0")
                            .with_child(element(p, "tgtEl").with_child(element(p, "sldTgt"))),
                    ),
                );
            list.children.insert(0, XmlNode::Element(main));
        }
        let main_id = main_id.unwrap_or_else(|| "main".to_owned());
        for child in &mut list.children {
            let XmlNode::Element(seq) = child else {
                continue;
            };
            if seq.local_name() != "seq" {
                continue;
            }
            let Some(node) = seq.child_mut("cTn") else {
                continue;
            };
            if node.attribute("nodeType") != Some("mainSeq") {
                continue;
            }
            if node.child("childTnLst").is_none() {
                node.children
                    .push(XmlNode::Element(element(p, "childTnLst")));
            }
            let Some(clicks) = node_children_mut(node) else {
                continue;
            };
            for (offset, (spid, write)) in automatic.iter().enumerate() {
                let duration = write
                    .duration_ms
                    .filter(|value| value.is_finite() && *value >= 1.0)
                    .map_or_else(
                        || "1".to_owned(),
                        |value| (value.round() as u64).to_string(),
                    );
                let start = element(p, "cond")
                    .with_attribute("evt", "onBegin")
                    .with_attribute("delay", "0")
                    .with_child(element(p, "tn").with_attribute("val", main_id.clone()));
                let click = par(
                    p,
                    &[("fill", "hold")],
                    vec![condition(p, "indefinite"), start],
                    vec![par(
                        p,
                        &[("fill", "hold")],
                        vec![condition(p, "0")],
                        vec![media_call(
                            p,
                            *spid,
                            "playFrom(0.0)",
                            &duration,
                            "afterEffect",
                            "1",
                        )],
                    )],
                );
                clicks.insert(offset, XmlNode::Element(click));
            }
        }
    }
    renumber(timing);
}
