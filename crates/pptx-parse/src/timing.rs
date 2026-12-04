//! Slide transitions and the main animation sequence of `p:timing`.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use serde::{Deserialize, Serialize};

use crate::xml::{XmlElement, XmlNode};

const P14_NS: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const P15_NS: &str = "http://schemas.microsoft.com/office/powerpoint/2012/main";
const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/// Transition kinds the slideshow plays; any other keeps its element's name and plays as a cut.
pub const TRANSITION_KINDS: [&str; 10] = [
    "none", "cut", "fade", "push", "wipe", "split", "reveal", "cover", "uncover", "zoom",
];

/// `p:transition`: how the slideshow brings a slide in, and when it moves past it.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideTransition {
    /// One of [`TRANSITION_KINDS`], or the local name of an effect the model does not play.
    pub kind: String,
    /// `left`, `right`, `up` and `down`, the diagonals `leftUp`, `rightUp`, `leftDown` and
    /// `rightDown`, `in` and `out`, and for a split `horizontalIn`, `horizontalOut`, `verticalIn`
    /// and `verticalOut`: the way the effect moves.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
    /// `thruBlk`: a fade, cut or reveal passes through black.
    #[serde(default, skip_serializing_if = "is_false")]
    pub through_black: bool,
    pub duration_ms: u32,
    pub advance_on_click: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub advance_after_ms: Option<u32>,
}

impl SlideTransition {
    /// What a slide without `p:transition` does.
    pub fn none() -> Self {
        Self {
            kind: "none".to_owned(),
            direction: None,
            through_black: false,
            duration_ms: 0,
            advance_on_click: true,
            advance_after_ms: None,
        }
    }

    /// Whether the slide needs no `p:transition`.
    pub fn is_none(&self) -> bool {
        self.kind == "none" && self.advance_on_click && self.advance_after_ms.is_none()
    }
}

/// The directions a modeled transition kind takes, its default first; empty for none.
pub fn transition_directions(kind: &str) -> &'static [&'static str] {
    match kind {
        "push" | "wipe" => &["left", "right", "up", "down"],
        "cover" | "uncover" => &[
            "left",
            "right",
            "up",
            "down",
            "leftUp",
            "rightUp",
            "leftDown",
            "rightDown",
        ],
        "split" => &["horizontalOut", "horizontalIn", "verticalOut", "verticalIn"],
        "reveal" => &["left", "right"],
        "zoom" => &["in", "out"],
        _ => &[],
    }
}

/// Whether a kind takes [`SlideTransition::through_black`].
pub fn transition_takes_black(kind: &str) -> bool {
    matches!(kind, "cut" | "fade" | "reveal")
}

/// `p:cTn/@presetClass`.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum AnimationClass {
    Entrance,
    Exit,
    Emphasis,
    Path,
    Verb,
    Media,
}

impl AnimationClass {
    fn from_preset(value: Option<&str>) -> Self {
        match value {
            Some("entr") => Self::Entrance,
            Some("exit") => Self::Exit,
            Some("emph") => Self::Emphasis,
            Some("path") => Self::Path,
            Some("mediacall") => Self::Media,
            _ => Self::Verb,
        }
    }

    fn preset(self) -> &'static str {
        match self {
            Self::Entrance => "entr",
            Self::Exit => "exit",
            Self::Emphasis => "emph",
            Self::Path => "path",
            Self::Verb => "verb",
            Self::Media => "mediacall",
        }
    }
}

/// When an effect starts: `p:cTn/@nodeType`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum AnimationTrigger {
    #[default]
    OnClick,
    WithPrevious,
    AfterPrevious,
}

/// Entrance and exit effects the slideshow plays.
pub const ENTRANCE_EFFECTS: [&str; 7] =
    ["appear", "fade", "fly", "float", "wipe", "zoom", "growTurn"];
/// Emphasis effects the slideshow plays.
pub const EMPHASIS_EFFECTS: [&str; 4] = ["pulse", "spin", "growShrink", "transparency"];

/// The modeled effects of a class.
pub fn animation_effects(class: AnimationClass) -> &'static [&'static str] {
    match class {
        AnimationClass::Entrance | AnimationClass::Exit => &ENTRANCE_EFFECTS,
        AnimationClass::Emphasis => &EMPHASIS_EFFECTS,
        _ => &[],
    }
}

/// The directions a modeled effect takes, its default first; empty when it takes none.
pub fn animation_directions(effect: &str) -> &'static [&'static str] {
    match effect {
        "fly" | "wipe" => &["bottom", "left", "right", "top"],
        "float" => &["up", "down"],
        "zoom" => &["object", "slide"],
        "spin" => &["clockwise", "counterClockwise"],
        "growShrink" => &["both", "horizontal", "vertical"],
        _ => &[],
    }
}

/// The amount a modeled effect takes by default: degrees of a spin, the percent a grow or shrink
/// scales to, or how transparent a transparency makes the shape.
pub fn animation_default_amount(effect: &str) -> Option<f64> {
    match effect {
        "spin" => Some(360.0),
        "growShrink" => Some(150.0),
        "transparency" => Some(50.0),
        _ => None,
    }
}

/// One effect of the main sequence, or a by-paragraph build of one.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AnimationEffect {
    /// `p:cTn/@id` of the effect, one per paragraph of a build, in its part.
    pub node_ids: Vec<u32>,
    /// `p:spTgt/@spid`; `None` for an effect on no shape, such as a sound.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_id: Option<u32>,
    /// `p:txEl/p:pRg`: the first and last paragraph an effect on part of the text builds.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub paragraphs: Option<[u32; 2]>,
    /// The text builds one paragraph after another, each its own effect.
    #[serde(default, skip_serializing_if = "is_false")]
    pub by_paragraph: bool,
    pub class: AnimationClass,
    /// A modeled effect of [`animation_effects`]; `None` plays as appear or disappear.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub effect: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub amount: Option<f64>,
    pub trigger: AnimationTrigger,
    pub delay_ms: u32,
    pub duration_ms: u32,
    /// `p:cTn/@grpId`, which pairs the effect with its `p:bldLst` entry.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub group_id: Option<u32>,
}

fn is_false(value: &bool) -> bool {
    !*value
}

fn number(value: Option<&str>) -> Option<u32> {
    value.and_then(|value| value.trim().parse::<u32>().ok())
}

fn flag(element: &XmlElement, name: &str) -> bool {
    matches!(element.attribute(name), Some("1" | "true" | "on"))
}

/// The namespace a prefix is bound to on `element` or above it, from `scopes` outermost first.
fn namespace_of<'a>(scopes: &[&'a XmlElement], prefix: &str) -> Option<&'a str> {
    let key = format!("xmlns:{prefix}");
    scopes
        .iter()
        .rev()
        .find_map(|element| element.attribute(&key))
}

/// The branch of an `mc:AlternateContent` a transition is read from: the first choice that
/// requires only PowerPoint 2010 and 2013 namespaces, else the fallback.
fn transition_branch<'a>(
    root: &'a XmlElement,
    alternate: &'a XmlElement,
) -> Option<&'a XmlElement> {
    let mut fallback = None;
    for branch in alternate.child_elements() {
        match branch.local_name() {
            "Choice" => {
                let Some(requires) = branch.attribute("Requires") else {
                    continue;
                };
                let scopes = [root, alternate, branch];
                let known = requires.split_whitespace().all(|prefix| {
                    namespace_of(&scopes, prefix).is_some_and(|uri| uri == P14_NS || uri == P15_NS)
                });
                if known && branch.child("transition").is_some() {
                    return Some(branch);
                }
            }
            "Fallback" if fallback.is_none() => fallback = Some(branch),
            _ => {}
        }
    }
    fallback
}

/// The `p:transition` the slide declares, directly or through `mc:AlternateContent`.
fn transition_element(root: &XmlElement) -> Option<&XmlElement> {
    for child in root.child_elements() {
        match child.local_name() {
            "transition" => return Some(child),
            "AlternateContent" if alternate_holds_transition(child) => {
                return transition_branch(root, child)?.child("transition");
            }
            _ => {}
        }
    }
    None
}

fn alternate_holds_transition(alternate: &XmlElement) -> bool {
    alternate
        .child_elements()
        .any(|branch| branch.child("transition").is_some())
}

fn direction_word(code: &str) -> Option<&'static str> {
    Some(match code {
        "l" => "left",
        "r" => "right",
        "u" => "up",
        "d" => "down",
        "lu" => "leftUp",
        "ru" => "rightUp",
        "ld" => "leftDown",
        "rd" => "rightDown",
        "in" => "in",
        "out" => "out",
        _ => return None,
    })
}

fn direction_code(word: &str) -> &'static str {
    match word {
        "right" => "r",
        "up" => "u",
        "down" => "d",
        "leftUp" => "lu",
        "rightUp" => "ru",
        "leftDown" => "ld",
        "rightDown" => "rd",
        "in" => "in",
        "out" => "out",
        _ => "l",
    }
}

fn speed_duration(speed: Option<&str>) -> u32 {
    match speed {
        Some("slow") => 1000,
        Some("med") => 750,
        _ => 500,
    }
}

fn duration_speed(duration: u32) -> &'static str {
    if duration <= 500 {
        "fast"
    } else if duration <= 750 {
        "med"
    } else {
        "slow"
    }
}

/// The effect child of a `p:transition`: anything but its sound and extensions.
fn transition_effect(transition: &XmlElement) -> Option<&XmlElement> {
    transition
        .child_elements()
        .find(|child| !matches!(child.local_name(), "sndAc" | "extLst"))
}

/// The slide's transition; `None` when it declares none.
pub(crate) fn parse_transition(root: &XmlElement) -> Option<SlideTransition> {
    let transition = transition_element(root)?;
    let duration = transition
        .attributes
        .iter()
        .find(|(key, _)| key.ends_with(":dur"))
        .and_then(|(_, value)| value.parse::<u32>().ok())
        .unwrap_or_else(|| speed_duration(transition.attribute("spd")));
    let mut parsed = SlideTransition {
        kind: "none".to_owned(),
        direction: None,
        through_black: false,
        duration_ms: duration,
        advance_on_click: !matches!(
            transition.attribute("advClick"),
            Some("0" | "false" | "off")
        ),
        advance_after_ms: number(transition.attribute("advTm")),
    };
    let Some(effect) = transition_effect(transition) else {
        parsed.duration_ms = 0;
        return Some(parsed);
    };
    let local = effect.local_name();
    let dir = |kind: &str| {
        let directions = transition_directions(kind);
        Some(
            effect
                .attribute("dir")
                .and_then(direction_word)
                .filter(|word| directions.contains(word))
                .unwrap_or(directions[0])
                .to_owned(),
        )
    };
    match local {
        "cut" | "fade" => {
            parsed.kind = local.to_owned();
            parsed.through_black = flag(effect, "thruBlk");
        }
        "push" | "wipe" => {
            parsed.kind = local.to_owned();
            parsed.direction = dir(local);
        }
        "cover" | "pull" => {
            parsed.kind = if local == "pull" { "uncover" } else { "cover" }.to_owned();
            parsed.direction = dir(&parsed.kind);
        }
        "split" => {
            parsed.kind = "split".to_owned();
            let vertical = effect.attribute("orient") == Some("vert");
            let inward = effect.attribute("dir") == Some("in");
            parsed.direction = Some(
                match (vertical, inward) {
                    (false, false) => "horizontalOut",
                    (false, true) => "horizontalIn",
                    (true, false) => "verticalOut",
                    (true, true) => "verticalIn",
                }
                .to_owned(),
            );
        }
        "reveal" => {
            parsed.kind = "reveal".to_owned();
            parsed.through_black = flag(effect, "thruBlk");
            parsed.direction = Some(
                if effect.attribute("dir") == Some("r") {
                    "right"
                } else {
                    "left"
                }
                .to_owned(),
            );
        }
        "zoom" => {
            parsed.kind = "zoom".to_owned();
            parsed.direction = Some(
                if effect.attribute("dir") == Some("out") {
                    "out"
                } else {
                    "in"
                }
                .to_owned(),
            );
        }
        "prstTrans" => {
            parsed.kind = effect.attribute("prst").unwrap_or("prstTrans").to_owned();
        }
        _ => parsed.kind = local.to_owned(),
    }
    Some(parsed)
}

/// A transition edit: the slide's transition becomes `Set`'s, or `Clear` removes it.
#[derive(Clone, Debug, PartialEq)]
pub enum TransitionWrite {
    Set(SlideTransition),
    Clear,
}

/// Where the slide's transition sits among the root's children.
fn transition_position(root: &XmlElement) -> Option<usize> {
    root.children.iter().position(|child| match child {
        XmlNode::Element(element) => {
            element.local_name() == "transition"
                || element.local_name() == "AlternateContent" && alternate_holds_transition(element)
        }
        XmlNode::Text(_) => false,
    })
}

/// Where a new `p:transition` or `p:timing` goes: after the elements of `p:sld` that come
/// before it, and before the rest.
fn insert_position(root: &XmlElement, after: &[&str]) -> usize {
    let mut position = 0;
    for (index, child) in root.children.iter().enumerate() {
        if let XmlNode::Element(element) = child {
            let local = element.local_name();
            let named = if local == "AlternateContent" && alternate_holds_transition(element) {
                "transition"
            } else {
                local
            };
            if after.contains(&named) {
                position = index + 1;
            }
        }
    }
    position
}

fn element(name: String) -> XmlElement {
    XmlElement::new(name)
}

/// The effect element a modeled transition writes, and its fallback when it needs PowerPoint
/// 2010.
fn modeled_effect(
    transition: &SlideTransition,
    p: &impl Fn(&str) -> String,
) -> (XmlElement, Option<XmlElement>) {
    let direction = transition.direction.as_deref();
    let black = |mut element: XmlElement| {
        if transition.through_black {
            element.set_attribute("thruBlk", "1");
        }
        element
    };
    let directed = |local: &str, default: &str| {
        let mut element = element(p(local));
        let word = direction.unwrap_or(default);
        if word != default {
            element.set_attribute("dir", direction_code(word));
        }
        element
    };
    match transition.kind.as_str() {
        "cut" => (black(element(p("cut"))), None),
        "fade" => (black(element(p("fade"))), None),
        "push" => (directed("push", "left"), None),
        "wipe" => (directed("wipe", "left"), None),
        "cover" => (directed("cover", "left"), None),
        "uncover" => (directed("pull", "left"), None),
        "zoom" => (directed("zoom", "in"), None),
        "split" => {
            let mut split = element(p("split"));
            let word = direction.unwrap_or("horizontalOut");
            if word.starts_with("vertical") {
                split.set_attribute("orient", "vert");
            }
            if word.ends_with("In") {
                split.set_attribute("dir", "in");
            }
            (split, None)
        }
        "reveal" => {
            let mut reveal = black(element("p14:reveal".to_owned()));
            if direction == Some("right") {
                reveal.set_attribute("dir", "r");
            }
            (reveal, Some(element(p("fade"))))
        }
        _ => (element(p("cut")), None),
    }
}

fn transition_shell(
    transition: &SlideTransition,
    p: &impl Fn(&str) -> String,
    duration: Option<&str>,
) -> XmlElement {
    let mut shell = element(p("transition"));
    if transition.kind != "none" {
        shell.set_attribute("spd", duration_speed(transition.duration_ms));
        if let Some(name) = duration {
            shell.set_attribute(name, transition.duration_ms.to_string());
        }
    }
    if !transition.advance_on_click {
        shell.set_attribute("advClick", "0");
    }
    if let Some(after) = transition.advance_after_ms {
        shell.set_attribute("advTm", after.to_string());
    }
    shell
}

/// Sets the timing attributes of every `p:transition` under `node`, keeping what else it holds.
fn retime(node: &mut XmlElement, transition: &SlideTransition, scopes: &mut Vec<XmlElement>) {
    if node.local_name() == "transition" {
        if node.attribute("spd").is_some() || transition_effect(node).is_some() {
            node.set_attribute("spd", duration_speed(transition.duration_ms));
        }
        let duration_key = node
            .attributes
            .keys()
            .find(|key| key.ends_with(":dur"))
            .cloned();
        let p14 = scopes
            .iter()
            .rev()
            .chain(std::iter::once(&*node))
            .flat_map(|scope| scope.attributes.iter())
            .find(|(key, value)| key.starts_with("xmlns:") && value.as_str() == P14_NS)
            .map(|(key, _)| key["xmlns:".len()..].to_owned());
        let exact = duration_speed(transition.duration_ms);
        let needs = speed_duration(Some(exact)) != transition.duration_ms;
        match (duration_key, p14) {
            (Some(key), _) => {
                node.set_attribute(key, transition.duration_ms.to_string());
            }
            (None, Some(prefix))
                if needs && !scopes.iter().any(|scope| scope.local_name() == "Fallback") =>
            {
                node.set_attribute(format!("{prefix}:dur"), transition.duration_ms.to_string());
            }
            _ => {}
        }
        if transition.advance_on_click {
            node.attributes.remove("advClick");
        } else {
            node.set_attribute("advClick", "0");
        }
        match transition.advance_after_ms {
            Some(after) => node.set_attribute("advTm", after.to_string()),
            None => {
                node.attributes.remove("advTm");
            }
        }
        return;
    }
    scopes.push(XmlElement {
        name: node.name.clone(),
        attributes: node.attributes.clone(),
        children: Vec::new(),
    });
    for child in &mut node.children {
        if let XmlNode::Element(child) = child {
            retime(child, transition, scopes);
        }
    }
    scopes.pop();
}

/// The sound and extensions a transition carries over a change of effect.
fn transition_extras(transition: Option<&XmlElement>) -> Vec<XmlNode> {
    transition
        .map(|transition| {
            transition
                .children
                .iter()
                .filter(|child| {
                    matches!(child, XmlNode::Element(element)
                        if matches!(element.local_name(), "sndAc" | "extLst"))
                })
                .cloned()
                .collect()
        })
        .unwrap_or_default()
}

/// Writes the slide's transition: retimes the declared one when only its timing changed, and
/// writes a new one, in `mc:AlternateContent` when it needs PowerPoint 2010, otherwise.
pub(crate) fn patch_transition(
    root: &mut XmlElement,
    write: &TransitionWrite,
    presentation_prefix: &str,
) {
    let p = |local: &str| {
        if presentation_prefix.is_empty() {
            local.to_owned()
        } else {
            format!("{presentation_prefix}:{local}")
        }
    };
    let position = transition_position(root);
    let transition = match write {
        TransitionWrite::Clear => {
            if let Some(position) = position {
                root.children.remove(position);
            }
            return;
        }
        TransitionWrite::Set(transition) if transition.is_none() => {
            if let Some(position) = position {
                root.children.remove(position);
            }
            return;
        }
        TransitionWrite::Set(transition) => transition,
    };
    let current = parse_transition(root);
    let same_effect = current.as_ref().is_some_and(|current| {
        current.kind == transition.kind
            && current.direction == transition.direction
            && current.through_black == transition.through_black
    });
    if let (Some(position), true) = (position, same_effect)
        && can_retime(root, position, transition)
    {
        let mut scopes = vec![XmlElement {
            name: String::new(),
            attributes: root_namespaces(root),
            children: Vec::new(),
        }];
        if let XmlNode::Element(existing) = &mut root.children[position] {
            retime(existing, transition, &mut scopes);
        }
        return;
    }
    let extras = transition_extras(transition_element(root));
    let replacement = if TRANSITION_KINDS.contains(&transition.kind.as_str()) {
        let (effect, fallback) = if transition.kind == "none" {
            (None, None)
        } else {
            let (effect, fallback) = modeled_effect(transition, &p);
            (Some(effect), fallback)
        };
        let exact =
            speed_duration(Some(duration_speed(transition.duration_ms))) == transition.duration_ms;
        if fallback.is_none() && (exact || transition.kind == "none") {
            let mut shell = transition_shell(transition, &p, None);
            shell.children.extend(effect.map(XmlNode::Element));
            shell.children.extend(extras);
            shell
        } else {
            let mut choice = transition_shell(transition, &p, Some("p14:dur"));
            choice.children.extend(effect.clone().map(XmlNode::Element));
            choice.children.extend(extras.clone());
            let mut plain = transition_shell(transition, &p, None);
            plain
                .children
                .extend(fallback.or(effect).map(XmlNode::Element));
            plain.children.extend(extras);
            element("mc:AlternateContent".to_owned())
                .with_attribute("xmlns:mc", MC_NS)
                .with_child(
                    element("mc:Choice".to_owned())
                        .with_attribute("xmlns:p14", P14_NS)
                        .with_attribute("Requires", "p14")
                        .with_child(choice),
                )
                .with_child(element("mc:Fallback".to_owned()).with_child(plain))
        }
    } else {
        return;
    };
    match position {
        Some(position) => root.children[position] = XmlNode::Element(replacement),
        None => {
            let at = insert_position(root, &["cSld", "clrMapOvr"]);
            root.children.insert(at, XmlNode::Element(replacement));
        }
    }
}

/// Whether retiming the declared transition gives it exactly `transition`'s duration: a duration
/// a speed names, or one it already spells out or can spell out in PowerPoint 2010's namespace.
fn can_retime(root: &XmlElement, position: usize, transition: &SlideTransition) -> bool {
    let XmlNode::Element(existing) = &root.children[position] else {
        return false;
    };
    let exact =
        speed_duration(Some(duration_speed(transition.duration_ms))) == transition.duration_ms;
    let mut nodes = vec![existing];
    nodes.extend(existing.descendants_named("transition"));
    let spelled = nodes.iter().any(|node| {
        node.local_name() == "transition" && node.attributes.keys().any(|key| key.ends_with(":dur"))
    });
    let declared = std::iter::once(root)
        .chain(std::iter::once(existing))
        .chain(existing.descendants_named("Choice"))
        .any(|scope| {
            scope
                .attributes
                .iter()
                .any(|(key, value)| key.starts_with("xmlns:") && value == P14_NS)
        });
    exact
        || transition.kind == "none"
        || spelled
        || declared && existing.local_name() != "transition"
}

fn root_namespaces(root: &XmlElement) -> BTreeMap<String, String> {
    root.attributes
        .iter()
        .filter(|(key, _)| key.starts_with("xmlns:"))
        .map(|(key, value)| (key.clone(), value.clone()))
        .collect()
}

fn time_node(par: &XmlElement) -> Option<&XmlElement> {
    par.child("cTn")
}

fn child_nodes(node: &XmlElement) -> impl Iterator<Item = &XmlElement> {
    node.child("childTnLst")
        .into_iter()
        .flat_map(|list| list.child_elements())
}

/// The `p:cTn` of the main sequence.
fn main_sequence(timing: &XmlElement) -> Option<&XmlElement> {
    let root = time_node(timing.child("tnLst")?.child("par")?)?;
    child_nodes(root)
        .filter(|node| node.local_name() == "seq")
        .filter_map(time_node)
        .find(|node| node.attribute("nodeType") == Some("mainSeq"))
}

fn node_delay(node: &XmlElement) -> u32 {
    node.child("stCondLst")
        .and_then(|list| list.child("cond"))
        .and_then(|condition| number(condition.attribute("delay")))
        .unwrap_or(0)
}

/// How long an effect runs: the latest end of the timed behaviors under it.
fn effect_duration(effect: &XmlElement) -> u32 {
    let mut longest = 0_u32;
    for node in effect.descendants_named("cTn") {
        let Some(duration) = number(node.attribute("dur")) else {
            continue;
        };
        let reversed = if flag(node, "autoRev") { 2 } else { 1 };
        let repeats = number(node.attribute("repeatCount"))
            .map_or(1.0, |count| (f64::from(count) / 1000.0).clamp(0.0, 1000.0));
        let span = f64::from(duration) * f64::from(reversed) * repeats;
        let end = f64::from(node_delay(node)) + span;
        longest = longest.max(end.min(f64::from(u32::MAX)) as u32);
    }
    longest
}

fn first_shape_target(effect: &XmlElement) -> Option<&XmlElement> {
    effect.descendants_named("spTgt").into_iter().next()
}

/// The modeled effect, direction and amount a preset names, if it is one the slideshow plays.
fn modeled_preset(
    class: AnimationClass,
    preset: u32,
    subtype: u32,
    effect: &XmlElement,
) -> Option<(&'static str, Option<String>, Option<f64>)> {
    let side = |subtype: u32| {
        Some(match subtype {
            1 => "top",
            2 => "right",
            4 => "bottom",
            8 => "left",
            _ => return None,
        })
    };
    match class {
        AnimationClass::Entrance | AnimationClass::Exit => match preset {
            1 => Some(("appear", None, None)),
            10 => Some(("fade", None, None)),
            2 => Some(("fly", side(subtype).map(str::to_owned), None))
                .filter(|(_, side, _)| side.is_some()),
            22 => Some(("wipe", side(subtype).map(str::to_owned), None))
                .filter(|(_, side, _)| side.is_some()),
            42 => Some(("float", Some("up".to_owned()), None)),
            47 => Some(("float", Some("down".to_owned()), None)),
            53 => Some((
                "zoom",
                Some(if subtype == 528 { "slide" } else { "object" }.to_owned()),
                None,
            )),
            31 => Some(("growTurn", None, None)),
            _ => None,
        },
        AnimationClass::Emphasis => match preset {
            26 => Some(("pulse", None, None)),
            8 => {
                let by = effect
                    .descendants_named("animRot")
                    .into_iter()
                    .find_map(|rotation| rotation.attribute("by")?.parse::<f64>().ok())
                    .unwrap_or(21_600_000.0);
                let direction = if by < 0.0 {
                    "counterClockwise"
                } else {
                    "clockwise"
                };
                Some((
                    "spin",
                    Some(direction.to_owned()),
                    Some((by.abs() / 60_000.0).round()),
                ))
            }
            6 => {
                let by = effect
                    .descendants_named("animScale")
                    .into_iter()
                    .find_map(|scale| scale.child("by"));
                let read = |name: &str| {
                    by.and_then(|by| by.attribute(name)?.parse::<f64>().ok())
                        .unwrap_or(150_000.0)
                };
                let (x, y) = (read("x"), read("y"));
                let (direction, amount) = if (x - y).abs() < 1.0 {
                    ("both", x)
                } else if (y - 100_000.0).abs() < 1.0 {
                    ("horizontal", x)
                } else if (x - 100_000.0).abs() < 1.0 {
                    ("vertical", y)
                } else {
                    ("both", x)
                };
                Some((
                    "growShrink",
                    Some(direction.to_owned()),
                    Some((amount / 1000.0).round()),
                ))
            }
            9 => {
                let opacity = effect
                    .descendants_named("set")
                    .into_iter()
                    .filter(|set| {
                        set.descendants_named("attrName")
                            .iter()
                            .any(|name| name.text_content() == "style.opacity")
                    })
                    .find_map(|set| {
                        set.child("to")?
                            .child("strVal")?
                            .attribute("val")?
                            .parse::<f64>()
                            .ok()
                    })
                    .unwrap_or(0.5);
                Some((
                    "transparency",
                    None,
                    Some(((1.0 - opacity.clamp(0.0, 1.0)) * 100.0).round()),
                ))
            }
            _ => None,
        },
        _ => None,
    }
}

fn parse_effect(par: &XmlElement, trigger: AnimationTrigger) -> Option<AnimationEffect> {
    let node = time_node(par)?;
    let id = number(node.attribute("id"))?;
    let class = AnimationClass::from_preset(node.attribute("presetClass"));
    let trigger = match node.attribute("nodeType") {
        Some("clickEffect") => AnimationTrigger::OnClick,
        Some("withEffect") => AnimationTrigger::WithPrevious,
        Some("afterEffect") => AnimationTrigger::AfterPrevious,
        _ => trigger,
    };
    let target = first_shape_target(node);
    let paragraphs = target
        .and_then(|target| target.child("txEl"))
        .and_then(|text| text.child("pRg"))
        .and_then(|range| {
            Some([
                number(range.attribute("st"))?,
                number(range.attribute("end"))?,
            ])
        });
    let modeled = number(node.attribute("presetID")).and_then(|preset| {
        modeled_preset(
            class,
            preset,
            number(node.attribute("presetSubtype")).unwrap_or(0),
            node,
        )
    });
    let (effect, direction, amount) = match modeled {
        Some((effect, direction, amount)) => (Some(effect.to_owned()), direction, amount),
        None => (None, None, None),
    };
    Some(AnimationEffect {
        node_ids: vec![id],
        shape_id: target.and_then(|target| number(target.attribute("spid"))),
        paragraphs,
        by_paragraph: false,
        class,
        effect,
        direction,
        amount,
        trigger,
        delay_ms: node_delay(node),
        duration_ms: effect_duration(node),
        group_id: number(node.attribute("grpId")),
    })
}

/// `(spid, grpId)` of the `p:bldP` entries that build text by paragraph.
fn paragraph_builds(timing: &XmlElement) -> HashSet<(u32, u32)> {
    timing
        .child("bldLst")
        .into_iter()
        .flat_map(|list| list.children_named("bldP"))
        .filter(|build| build.attribute("build") == Some("p"))
        .filter_map(|build| {
            Some((
                number(build.attribute("spid"))?,
                number(build.attribute("grpId")).unwrap_or(0),
            ))
        })
        .collect()
}

/// Joins the runs of one effect per paragraph that a by-paragraph build writes into one effect.
fn join_paragraph_builds(
    effects: Vec<AnimationEffect>,
    builds: &HashSet<(u32, u32)>,
) -> Vec<AnimationEffect> {
    let mut joined: Vec<AnimationEffect> = Vec::with_capacity(effects.len());
    let mut last_end: Option<u32> = None;
    for effect in effects {
        let build = effect
            .shape_id
            .zip(effect.group_id)
            .is_some_and(|key| builds.contains(&key));
        if let (true, Some([start, end]), Some(previous)) =
            (build, effect.paragraphs, joined.last_mut())
        {
            let continues = previous.shape_id == effect.shape_id
                && previous.group_id == effect.group_id
                && (previous.by_paragraph || previous.paragraphs.is_some())
                && last_end.is_some_and(|last| start > last)
                && previous.class == effect.class
                && previous.effect == effect.effect
                && previous.direction == effect.direction
                && previous.amount == effect.amount
                && previous.trigger == effect.trigger
                && previous.delay_ms == effect.delay_ms
                && previous.duration_ms == effect.duration_ms;
            if continues {
                previous.node_ids.extend(effect.node_ids);
                previous.by_paragraph = true;
                previous.paragraphs = None;
                last_end = Some(end);
                continue;
            }
        }
        last_end = if build {
            effect.paragraphs.map(|[_, end]| end)
        } else {
            None
        };
        joined.push(effect);
    }
    joined
}

/// The effects of the slide's main sequence, in the order they play.
pub(crate) fn parse_animations(root: &XmlElement) -> Vec<AnimationEffect> {
    let Some(timing) = root.child("timing") else {
        return Vec::new();
    };
    let Some(main) = main_sequence(timing) else {
        return Vec::new();
    };
    let mut effects = Vec::new();
    for click in child_nodes(main).filter(|node| node.local_name() == "par") {
        let Some(click) = time_node(click) else {
            continue;
        };
        for (group_index, group) in child_nodes(click)
            .filter(|node| node.local_name() == "par")
            .enumerate()
        {
            let Some(group) = time_node(group) else {
                continue;
            };
            for (index, par) in child_nodes(group)
                .filter(|node| node.local_name() == "par")
                .enumerate()
            {
                let trigger = match (group_index, index) {
                    (0, 0) => AnimationTrigger::OnClick,
                    (_, 0) => AnimationTrigger::AfterPrevious,
                    _ => AnimationTrigger::WithPrevious,
                };
                if let Some(effect) = parse_effect(par, trigger) {
                    effects.push(effect);
                }
            }
        }
    }
    join_paragraph_builds(effects, &paragraph_builds(timing))
}

/// Where a written effect points.
#[derive(Clone, Debug, PartialEq)]
pub enum EffectTarget {
    /// A shape by its indices in the slide's shape tree as written, top level first.
    Path(Vec<usize>),
    /// A source shape the model does not hold, by `p:cNvPr/@id`.
    Source(u32),
    /// No shape, as a sound's.
    None,
}

/// One effect of a written main sequence.
#[derive(Clone, Debug, PartialEq)]
pub struct EffectWrite {
    /// The source part's effect nodes, by `p:cTn/@id`, that this effect writes again with only
    /// its start and ids changed; empty to write it from the model.
    pub source_nodes: Vec<u32>,
    pub target: EffectTarget,
    pub class: AnimationClass,
    pub effect: Option<String>,
    pub direction: Option<String>,
    pub amount: Option<f64>,
    pub trigger: AnimationTrigger,
    pub delay_ms: u32,
    pub duration_ms: u32,
    /// The paragraph ranges a written effect builds, one effect each; empty for the whole
    /// shape. For an effect kept from the source, the ranges its nodes take instead of theirs, a
    /// build repeating its last node for each range past them; empty keeps them.
    pub paragraphs: Vec<[u32; 2]>,
    /// Builds one paragraph after another, so its `p:bldP` says `build="p"`.
    pub by_paragraph: bool,
    pub group_id: Option<u32>,
    /// The target holds text, so the effect takes a `p:bldP`.
    pub text: bool,
}

/// The slide's main sequence as edits leave it.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct TimingWrite {
    pub effects: Vec<EffectWrite>,
    /// The main sequence stays as the source has it; only `media` is written.
    pub keep_main_sequence: bool,
    /// Media shapes whose playback nodes are written anew.
    pub media: Vec<crate::MediaTimingWrite>,
}

/// Effect nodes of the source timing by `p:cTn/@id`, as the `p:par` holding each.
fn source_effects(timing: &XmlElement) -> HashMap<u32, XmlElement> {
    let mut found = HashMap::new();
    let Some(main) = main_sequence(timing) else {
        return found;
    };
    for click in child_nodes(main).filter_map(time_node) {
        for group in child_nodes(click).filter_map(time_node) {
            for par in child_nodes(group) {
                if let Some(id) = time_node(par).and_then(|node| number(node.attribute("id"))) {
                    found.insert(id, par.clone());
                }
            }
        }
    }
    found
}

/// The sequences of the timing root other than the main one, such as triggers.
fn other_sequences(timing: &XmlElement) -> Vec<XmlElement> {
    let Some(root) = timing
        .child("tnLst")
        .and_then(|list| list.child("par"))
        .and_then(time_node)
    else {
        return Vec::new();
    };
    child_nodes(root)
        .filter(|node| {
            !(node.local_name() == "seq"
                && time_node(node).and_then(|node| node.attribute("nodeType")) == Some("mainSeq"))
        })
        .cloned()
        .collect()
}

struct Ids {
    next: u32,
}

impl Ids {
    fn take(&mut self) -> String {
        let id = self.next;
        self.next += 1;
        id.to_string()
    }

    /// Gives every `p:cTn` under `element` a fresh id, noting each old id's new one in `renamed`.
    fn assign(&mut self, element: &mut XmlElement, renamed: &mut HashMap<String, String>) {
        if element.local_name() == "cTn" {
            let id = self.take();
            if let Some(old) = element.attribute("id") {
                renamed.insert(old.to_owned(), id.clone());
            }
            element.set_attribute("id", id);
        }
        for child in &mut element.children {
            if let XmlNode::Element(child) = child {
                self.assign(child, renamed);
            }
        }
    }
}

fn relink(element: &mut XmlElement, renamed: &HashMap<String, String>) {
    if element.local_name() == "tn"
        && let Some(id) = element.attribute("val").and_then(|old| renamed.get(old))
    {
        element.set_attribute("val", id.clone());
    }
    for child in &mut element.children {
        if let XmlNode::Element(child) = child {
            relink(child, renamed);
        }
    }
}

fn shape_ids_in(element: &XmlElement, ids: &mut BTreeSet<u32>) {
    for target in element.descendants_named("spTgt") {
        if let Some(id) = number(target.attribute("spid")) {
            ids.insert(id);
        }
    }
}

fn set_paragraph_ranges(element: &mut XmlElement, [start, end]: [u32; 2]) {
    if element.local_name() == "pRg" {
        element.set_attribute("st", start.to_string());
        element.set_attribute("end", end.to_string());
    }
    for child in &mut element.children {
        if let XmlNode::Element(child) = child {
            set_paragraph_ranges(child, [start, end]);
        }
    }
}

fn set_shape_targets(element: &mut XmlElement, from: u32, to: u32) {
    if element.local_name() == "spTgt" && number(element.attribute("spid")) == Some(from) {
        element.set_attribute("spid", to.to_string());
    }
    for child in &mut element.children {
        if let XmlNode::Element(child) = child {
            set_shape_targets(child, from, to);
        }
    }
}

/// Builds the XML of modeled effects with the part's PresentationML prefix.
struct Effects<'a> {
    p: &'a dyn Fn(&str) -> String,
}

impl Effects<'_> {
    fn el(&self, local: &str) -> XmlElement {
        element((self.p)(local))
    }

    fn target(&self, spid: u32, paragraphs: Option<[u32; 2]>) -> XmlElement {
        let mut shape = self.el("spTgt").with_attribute("spid", spid.to_string());
        if let Some([start, end]) = paragraphs {
            shape = shape.with_child(
                self.el("txEl").with_child(
                    self.el("pRg")
                        .with_attribute("st", start.to_string())
                        .with_attribute("end", end.to_string()),
                ),
            );
        }
        self.el("tgtEl").with_child(shape)
    }

    #[allow(clippy::too_many_arguments)]
    fn behavior(
        &self,
        ids: &mut Ids,
        target: &XmlElement,
        duration: u32,
        delay: Option<u32>,
        attributes: &[&str],
        additive: bool,
        reverse: bool,
    ) -> XmlElement {
        let mut node = self
            .el("cTn")
            .with_attribute("id", ids.take())
            .with_attribute("dur", duration.max(1).to_string())
            .with_attribute("fill", "hold");
        if reverse {
            node.set_attribute("autoRev", "1");
        }
        if let Some(delay) = delay {
            node = node.with_child(
                self.el("stCondLst")
                    .with_child(self.el("cond").with_attribute("delay", delay.to_string())),
            );
        }
        let mut behavior = self.el("cBhvr");
        if additive {
            behavior.set_attribute("additive", "base");
        }
        behavior = behavior.with_child(node).with_child(target.clone());
        if !attributes.is_empty() {
            let mut names = self.el("attrNameLst");
            for name in attributes {
                names = names.with_child(self.el("attrName").with_text(*name));
            }
            behavior = behavior.with_child(names);
        }
        behavior
    }

    fn visibility(
        &self,
        ids: &mut Ids,
        target: &XmlElement,
        visible: bool,
        delay: u32,
    ) -> XmlElement {
        self.el("set")
            .with_child(self.behavior(
                ids,
                target,
                1,
                Some(delay),
                &["style.visibility"],
                false,
                false,
            ))
            .with_child(
                self.el("to").with_child(
                    self.el("strVal")
                        .with_attribute("val", if visible { "visible" } else { "hidden" }),
                ),
            )
    }

    fn filter(
        &self,
        ids: &mut Ids,
        target: &XmlElement,
        entering: bool,
        filter: &str,
        duration: u32,
    ) -> XmlElement {
        self.el("animEffect")
            .with_attribute("transition", if entering { "in" } else { "out" })
            .with_attribute("filter", filter)
            .with_child(self.behavior(ids, target, duration, None, &[], false, false))
    }

    fn property(
        &self,
        ids: &mut Ids,
        target: &XmlElement,
        name: &str,
        from: &str,
        to: &str,
        duration: u32,
    ) -> XmlElement {
        let value = |time: &str, value: &str| {
            self.el("tav").with_attribute("tm", time).with_child(
                self.el("val")
                    .with_child(self.el("strVal").with_attribute("val", value)),
            )
        };
        self.el("anim")
            .with_attribute("calcmode", "lin")
            .with_attribute("valueType", "num")
            .with_child(self.behavior(ids, target, duration, None, &[name], true, false))
            .with_child(
                self.el("tavLst")
                    .with_child(value("0", from))
                    .with_child(value("100000", to)),
            )
    }

    fn scale(
        &self,
        ids: &mut Ids,
        target: &XmlElement,
        x: f64,
        y: f64,
        duration: u32,
        reverse: bool,
    ) -> XmlElement {
        self.el("animScale")
            .with_child(self.behavior(ids, target, duration, None, &[], false, reverse))
            .with_child(
                self.el("by")
                    .with_attribute("x", format!("{}", (x * 1000.0).round() as i64))
                    .with_attribute("y", format!("{}", (y * 1000.0).round() as i64)),
            )
    }

    /// The behaviors of a modeled effect on one target.
    #[allow(clippy::too_many_arguments)]
    fn behaviors(
        &self,
        ids: &mut Ids,
        target: &XmlElement,
        class: AnimationClass,
        effect: &str,
        direction: Option<&str>,
        amount: Option<f64>,
        duration: u32,
    ) -> Vec<XmlElement> {
        let entering = class == AnimationClass::Entrance;
        let end = duration.saturating_sub(1);
        let show = |ids: &mut Ids| self.visibility(ids, target, true, 0);
        let hide = |ids: &mut Ids| self.visibility(ids, target, false, end);
        let mut nodes = Vec::new();
        match (class, effect) {
            (AnimationClass::Emphasis, "pulse") => {
                nodes.push(self.scale(ids, target, 105.0, 105.0, duration / 2, true));
            }
            (AnimationClass::Emphasis, "spin") => {
                let degrees = amount.unwrap_or(360.0);
                let signed = if direction == Some("counterClockwise") {
                    -degrees
                } else {
                    degrees
                };
                nodes.push(
                    self.el("animRot")
                        .with_attribute("by", format!("{}", (signed * 60_000.0).round() as i64))
                        .with_child(self.behavior(
                            ids,
                            target,
                            duration,
                            None,
                            &["r"],
                            false,
                            false,
                        )),
                );
            }
            (AnimationClass::Emphasis, "growShrink") => {
                let percent = amount.unwrap_or(150.0);
                let (x, y) = match direction {
                    Some("horizontal") => (percent, 100.0),
                    Some("vertical") => (100.0, percent),
                    _ => (percent, percent),
                };
                nodes.push(self.scale(ids, target, x, y, duration, false));
            }
            (AnimationClass::Emphasis, "transparency") => {
                let opacity = 1.0 - amount.unwrap_or(50.0).clamp(0.0, 100.0) / 100.0;
                let value = format!("{}", (opacity * 100.0).round() / 100.0);
                nodes.push(
                    self.el("set")
                        .with_child(self.behavior(
                            ids,
                            target,
                            duration,
                            None,
                            &["style.opacity"],
                            false,
                            false,
                        ))
                        .with_child(
                            self.el("to")
                                .with_child(self.el("strVal").with_attribute("val", value.clone())),
                        ),
                );
                let mut image = self
                    .el("animEffect")
                    .with_attribute("filter", "image")
                    .with_attribute("prLst", format!("opacity: {value}"));
                let mut behavior = self.behavior(ids, target, duration, None, &[], false, false);
                behavior.set_attribute("rctx", "IE");
                image = image.with_child(behavior);
                nodes.push(image);
            }
            (_, "appear") => nodes.push(if entering { show(ids) } else { hide(ids) }),
            (_, "fade") => {
                if entering {
                    nodes.push(show(ids));
                    nodes.push(self.filter(ids, target, true, "fade", duration));
                } else {
                    nodes.push(self.filter(ids, target, false, "fade", duration));
                    nodes.push(hide(ids));
                }
            }
            (_, "fly") => {
                let (x, y) = match direction.unwrap_or("bottom") {
                    "top" => ("#ppt_x", "0-#ppt_h/2"),
                    "left" => ("0-#ppt_w/2", "#ppt_y"),
                    "right" => ("1+#ppt_w/2", "#ppt_y"),
                    _ => ("#ppt_x", "1+#ppt_h/2"),
                };
                if entering {
                    nodes.push(show(ids));
                    nodes.push(self.property(ids, target, "ppt_x", x, "#ppt_x", duration));
                    nodes.push(self.property(ids, target, "ppt_y", y, "#ppt_y", duration));
                } else {
                    nodes.push(self.property(ids, target, "ppt_x", "#ppt_x", x, duration));
                    nodes.push(self.property(ids, target, "ppt_y", "#ppt_y", y, duration));
                    nodes.push(hide(ids));
                }
            }
            (_, "float") => {
                let up = direction != Some("down");
                let offset = match (entering, up) {
                    (true, true) | (false, false) => "#ppt_y+.1",
                    _ => "#ppt_y-.1",
                };
                if entering {
                    nodes.push(show(ids));
                    nodes.push(self.filter(ids, target, true, "fade", duration));
                    nodes.push(self.property(ids, target, "ppt_x", "#ppt_x", "#ppt_x", duration));
                    nodes.push(self.property(ids, target, "ppt_y", offset, "#ppt_y", duration));
                } else {
                    nodes.push(self.filter(ids, target, false, "fade", duration));
                    nodes.push(self.property(ids, target, "ppt_x", "#ppt_x", "#ppt_x", duration));
                    nodes.push(self.property(ids, target, "ppt_y", "#ppt_y", offset, duration));
                    nodes.push(hide(ids));
                }
            }
            (_, "wipe") => {
                let filter = match direction.unwrap_or("bottom") {
                    "top" => "wipe(down)",
                    "left" => "wipe(right)",
                    "right" => "wipe(left)",
                    _ => "wipe(up)",
                };
                if entering {
                    nodes.push(show(ids));
                    nodes.push(self.filter(ids, target, true, filter, duration));
                } else {
                    nodes.push(self.filter(ids, target, false, filter, duration));
                    nodes.push(hide(ids));
                }
            }
            (_, "zoom") | (_, "growTurn") => {
                let (from, to) = if entering {
                    ("0", "#ppt_w")
                } else {
                    ("#ppt_w", "0")
                };
                let (from_h, to_h) = if entering {
                    ("0", "#ppt_h")
                } else {
                    ("#ppt_h", "0")
                };
                if entering {
                    nodes.push(show(ids));
                }
                nodes.push(self.property(ids, target, "ppt_w", from, to, duration));
                nodes.push(self.property(ids, target, "ppt_h", from_h, to_h, duration));
                if effect == "growTurn" {
                    let (start, finish) = if entering { ("-90", "0") } else { ("0", "90") };
                    nodes.push(self.property(
                        ids,
                        target,
                        "style.rotation",
                        start,
                        finish,
                        duration,
                    ));
                } else if direction == Some("slide") {
                    let (x0, x1) = if entering {
                        ("0.5", "#ppt_x")
                    } else {
                        ("#ppt_x", "0.5")
                    };
                    let (y0, y1) = if entering {
                        ("0.5", "#ppt_y")
                    } else {
                        ("#ppt_y", "0.5")
                    };
                    nodes.push(self.property(ids, target, "ppt_x", x0, x1, duration));
                    nodes.push(self.property(ids, target, "ppt_y", y0, y1, duration));
                }
                nodes.push(self.filter(ids, target, entering, "fade", duration));
                if !entering {
                    nodes.push(hide(ids));
                }
            }
            _ => nodes.push(if entering { show(ids) } else { hide(ids) }),
        }
        nodes
    }
}

/// `presetID` and `presetSubtype` of a modeled effect.
fn preset_of(class: AnimationClass, effect: &str, direction: Option<&str>) -> (u32, u32) {
    let side = |default: u32| match direction {
        Some("top") => 1,
        Some("right") => 2,
        Some("bottom") => 4,
        Some("left") => 8,
        _ => default,
    };
    match (class, effect) {
        (AnimationClass::Emphasis, "pulse") => (26, 0),
        (AnimationClass::Emphasis, "spin") => (8, 0),
        (AnimationClass::Emphasis, "growShrink") => (6, 0),
        (AnimationClass::Emphasis, "transparency") => (9, 0),
        (_, "appear") => (1, 0),
        (_, "fade") => (10, 0),
        (_, "fly") => (2, side(4)),
        (_, "wipe") => (22, side(4)),
        (_, "float") => (if direction == Some("down") { 47 } else { 42 }, 0),
        (_, "zoom") => (53, if direction == Some("slide") { 528 } else { 16 }),
        (_, "growTurn") => (31, 0),
        _ => (1, 0),
    }
}

fn node_type(trigger: AnimationTrigger) -> &'static str {
    match trigger {
        AnimationTrigger::OnClick => "clickEffect",
        AnimationTrigger::WithPrevious => "withEffect",
        AnimationTrigger::AfterPrevious => "afterEffect",
    }
}

/// One effect node ready to place: its `p:par`, when it starts and how long it runs.
struct Placed {
    par: XmlElement,
    trigger: AnimationTrigger,
    delay: u32,
    duration: u32,
    /// It is the source part's, so `p:tn` references to its nodes follow their new ids.
    source: bool,
}

/// Writes the slide's `p:timing` for `write`: kept effects with fresh ids and starts, modeled
/// ones from their settings, the other sequences of the source when every shape they name is
/// still there, and `p:bldLst` for them. Removes it when nothing is left.
pub(crate) fn patch_timing(
    root: &mut XmlElement,
    write: &TimingWrite,
    presentation_prefix: &str,
    final_ids: &dyn Fn(&[usize]) -> Option<u32>,
    live_ids: &BTreeSet<u32>,
) {
    let p = |local: &str| {
        if presentation_prefix.is_empty() {
            local.to_owned()
        } else {
            format!("{presentation_prefix}:{local}")
        }
    };
    let builder = Effects { p: &p };
    let position = root.children.iter().position(
        |child| matches!(child, XmlNode::Element(element) if element.local_name() == "timing"),
    );
    let source = position.and_then(|position| match &root.children[position] {
        XmlNode::Element(element) => Some(element.clone()),
        XmlNode::Text(_) => None,
    });
    let sources = source.as_ref().map(source_effects).unwrap_or_default();
    let builds: Vec<XmlElement> = source
        .as_ref()
        .and_then(|timing| timing.child("bldLst"))
        .map(|list| list.child_elements().cloned().collect())
        .unwrap_or_default();
    let others: Vec<XmlElement> = source
        .as_ref()
        .map(other_sequences)
        .unwrap_or_default()
        .into_iter()
        .filter(|sequence| {
            let mut named = BTreeSet::new();
            shape_ids_in(sequence, &mut named);
            named.iter().all(|id| live_ids.contains(id))
        })
        .collect();
    let mut ids = Ids { next: 3 };
    let mut used_groups: HashMap<u32, BTreeSet<u32>> = HashMap::new();
    for sequence in &others {
        for node in sequence.descendants_named("cTn") {
            if let (Some(group), Some(spid)) = (
                number(node.attribute("grpId")),
                first_shape_target(node).and_then(|target| number(target.attribute("spid"))),
            ) {
                used_groups.entry(spid).or_default().insert(group);
            }
        }
    }
    let mut resolved: Vec<(Option<u32>, &EffectWrite)> = Vec::new();
    for effect in &write.effects {
        let spid = match &effect.target {
            EffectTarget::Path(path) => final_ids(path),
            EffectTarget::Source(id) => Some(*id).filter(|id| live_ids.contains(id)),
            EffectTarget::None => None,
        };
        if matches!(
            effect.target,
            EffectTarget::Path(_) | EffectTarget::Source(_)
        ) && spid.is_none()
        {
            continue;
        }
        if let (Some(spid), Some(group), false) =
            (spid, effect.group_id, effect.source_nodes.is_empty())
        {
            used_groups.entry(spid).or_default().insert(group);
        }
        resolved.push((spid, effect));
    }
    let mut entries: Vec<XmlElement> = Vec::new();
    let mut seen_builds: HashSet<(u32, u32)> = HashSet::new();
    let mut placed: Vec<Placed> = Vec::new();
    for (spid, effect) in resolved {
        let kept: Vec<&XmlElement> = effect
            .source_nodes
            .iter()
            .filter_map(|id| sources.get(id))
            .collect();
        let raw = !effect.source_nodes.is_empty() && kept.len() == effect.source_nodes.len();
        let group = if raw {
            effect.group_id
        } else {
            spid.map(|spid| {
                let used = used_groups.entry(spid).or_default();
                let group = (0..).find(|group| !used.contains(group)).unwrap_or(0);
                used.insert(group);
                group
            })
        };
        if raw {
            let kept: Vec<XmlElement> = if effect.paragraphs.is_empty() {
                kept.into_iter().cloned().collect()
            } else if effect.by_paragraph {
                effect
                    .paragraphs
                    .iter()
                    .enumerate()
                    .map(|(index, range)| {
                        let mut par = kept[index.min(kept.len() - 1)].clone();
                        set_paragraph_ranges(&mut par, *range);
                        par
                    })
                    .collect()
            } else {
                kept.into_iter()
                    .map(|par| {
                        let mut par = par.clone();
                        set_paragraph_ranges(&mut par, effect.paragraphs[0]);
                        par
                    })
                    .collect()
            };
            for (index, mut par) in kept.into_iter().enumerate() {
                let old =
                    first_shape_target(&par).and_then(|target| number(target.attribute("spid")));
                if let (Some(old), Some(new)) = (old, spid)
                    && old != new
                {
                    set_shape_targets(&mut par, old, new);
                }
                let delay = if let Some(node) = par.child_mut("cTn") {
                    node.set_attribute("nodeType", node_type(effect.trigger));
                    if index == 0 {
                        set_node_delay(node, effect.delay_ms, &p);
                    }
                    node_delay(node)
                } else {
                    effect.delay_ms
                };
                let duration = par.child("cTn").map(effect_duration).unwrap_or(0);
                placed.push(Placed {
                    par,
                    trigger: effect.trigger,
                    delay,
                    duration,
                    source: true,
                });
            }
            if let (Some(old_spid), Some(spid), Some(group)) = (
                sources
                    .get(&effect.source_nodes[0])
                    .and_then(first_shape_target)
                    .and_then(|target| number(target.attribute("spid"))),
                spid,
                effect.group_id,
            ) && seen_builds.insert((spid, group))
                && let Some(entry) = builds.iter().find(|entry| {
                    number(entry.attribute("spid")) == Some(old_spid)
                        && number(entry.attribute("grpId")).unwrap_or(0) == group
                })
            {
                let mut entry = entry.clone();
                entry.set_attribute("spid", spid.to_string());
                entries.push(entry);
            }
            continue;
        }
        let Some(spid) = spid else {
            continue;
        };
        let Some(name) = effect.effect.as_deref() else {
            continue;
        };
        let (preset, subtype) = preset_of(effect.class, name, effect.direction.as_deref());
        let ranges: Vec<Option<[u32; 2]>> = if effect.paragraphs.is_empty() {
            vec![None]
        } else {
            effect.paragraphs.iter().copied().map(Some).collect()
        };
        for range in ranges {
            let target = builder.target(spid, range);
            let mut node = builder
                .el("cTn")
                .with_attribute("id", ids.take())
                .with_attribute("presetID", preset.to_string())
                .with_attribute("presetClass", effect.class.preset())
                .with_attribute("presetSubtype", subtype.to_string())
                .with_attribute("fill", "hold")
                .with_attribute("nodeType", node_type(effect.trigger));
            if let Some(group) = group {
                node.set_attribute("grpId", group.to_string());
            }
            let mut children = builder.el("childTnLst");
            for behavior in builder.behaviors(
                &mut ids,
                &target,
                effect.class,
                name,
                effect.direction.as_deref(),
                effect.amount,
                effect.duration_ms,
            ) {
                children = children.with_child(behavior);
            }
            node = node
                .with_child(
                    builder.el("stCondLst").with_child(
                        builder
                            .el("cond")
                            .with_attribute("delay", effect.delay_ms.to_string()),
                    ),
                )
                .with_child(children);
            placed.push(Placed {
                par: builder.el("par").with_child(node),
                trigger: effect.trigger,
                delay: effect.delay_ms,
                duration: effect.duration_ms,
                source: false,
            });
        }
        if let (true, Some(group)) = (effect.text, group)
            && seen_builds.insert((spid, group))
        {
            let mut entry = builder
                .el("bldP")
                .with_attribute("spid", spid.to_string())
                .with_attribute("grpId", group.to_string());
            if effect.by_paragraph {
                entry.set_attribute("build", "p");
            } else {
                entry.set_attribute("animBg", "1");
            }
            entries.push(entry);
        }
    }
    for sequence in &others {
        for node in sequence.descendants_named("cTn") {
            if let (Some(group), Some(spid)) = (
                number(node.attribute("grpId")),
                first_shape_target(node).and_then(|target| number(target.attribute("spid"))),
            ) && seen_builds.insert((spid, group))
                && let Some(entry) = builds.iter().find(|entry| {
                    number(entry.attribute("spid")) == Some(spid)
                        && number(entry.attribute("grpId")).unwrap_or(0) == group
                })
            {
                entries.push(entry.clone());
            }
        }
    }
    if placed.is_empty() && others.is_empty() {
        if let Some(position) = position {
            root.children.remove(position);
        }
        return;
    }
    let mut clicks: Vec<(bool, Vec<Vec<Placed>>)> = Vec::new();
    for effect in placed {
        match effect.trigger {
            AnimationTrigger::OnClick => clicks.push((false, vec![vec![effect]])),
            AnimationTrigger::WithPrevious => match clicks.last_mut() {
                Some((_, groups)) => groups.last_mut().unwrap().push(effect),
                None => clicks.push((true, vec![vec![effect]])),
            },
            AnimationTrigger::AfterPrevious => match clicks.last_mut() {
                Some((_, groups)) => groups.push(vec![effect]),
                None => clicks.push((true, vec![vec![effect]])),
            },
        }
    }
    let mut ids = Ids { next: 3 };
    let mut renamed = HashMap::new();
    let mut numbered = Vec::with_capacity(clicks.len());
    for (automatic, groups) in clicks {
        let click_id = ids.take();
        let mut timed = Vec::with_capacity(groups.len());
        let mut start: u64 = 0;
        for mut group in groups {
            let group_id = ids.take();
            let end = group
                .iter()
                .map(|effect| u64::from(effect.delay) + u64::from(effect.duration))
                .max()
                .unwrap_or(0);
            for effect in &mut group {
                if effect.source {
                    ids.assign(&mut effect.par, &mut renamed);
                } else {
                    ids.assign(&mut effect.par, &mut HashMap::new());
                }
            }
            timed.push((group_id, start, group));
            start += end;
        }
        numbered.push((automatic, click_id, timed));
    }
    let mut others = others;
    for sequence in &mut others {
        ids.assign(sequence, &mut renamed);
    }
    for (_, _, timed) in &mut numbered {
        for (_, _, group) in timed {
            for effect in group.iter_mut().filter(|effect| effect.source) {
                relink(&mut effect.par, &renamed);
            }
        }
    }
    for sequence in &mut others {
        relink(sequence, &renamed);
    }
    let mut main_children = builder.el("childTnLst");
    for (automatic, click_id, timed) in numbered {
        let mut conditions = builder
            .el("stCondLst")
            .with_child(builder.el("cond").with_attribute("delay", "indefinite"));
        if automatic {
            conditions = conditions.with_child(
                builder
                    .el("cond")
                    .with_attribute("evt", "onBegin")
                    .with_attribute("delay", "0")
                    .with_child(builder.el("tn").with_attribute("val", "2")),
            );
        }
        let mut group_list = builder.el("childTnLst");
        for (group_id, start, group) in timed {
            let mut effect_list = builder.el("childTnLst");
            for effect in group {
                effect_list = effect_list.with_child(effect.par);
            }
            group_list = group_list.with_child(
                builder.el("par").with_child(
                    builder
                        .el("cTn")
                        .with_attribute("id", group_id)
                        .with_attribute("fill", "hold")
                        .with_child(builder.el("stCondLst").with_child(
                            builder.el("cond").with_attribute(
                                "delay",
                                start.min(u64::from(u32::MAX)).to_string(),
                            ),
                        ))
                        .with_child(effect_list),
                ),
            );
        }
        main_children = main_children.with_child(
            builder.el("par").with_child(
                builder
                    .el("cTn")
                    .with_attribute("id", click_id)
                    .with_attribute("fill", "hold")
                    .with_child(conditions)
                    .with_child(group_list),
            ),
        );
    }
    let slide_condition = |event: &str| {
        builder
            .el("cond")
            .with_attribute("evt", event)
            .with_attribute("delay", "0")
            .with_child(builder.el("tgtEl").with_child(builder.el("sldTgt")))
    };
    let mut root_children = builder.el("childTnLst");
    if main_children
        .children
        .iter()
        .any(|child| matches!(child, XmlNode::Element(_)))
    {
        root_children = root_children.with_child(
            builder
                .el("seq")
                .with_attribute("concurrent", "1")
                .with_attribute("nextAc", "seek")
                .with_child(
                    builder
                        .el("cTn")
                        .with_attribute("id", "2")
                        .with_attribute("dur", "indefinite")
                        .with_attribute("nodeType", "mainSeq")
                        .with_child(main_children),
                )
                .with_child(
                    builder
                        .el("prevCondLst")
                        .with_child(slide_condition("onPrev")),
                )
                .with_child(
                    builder
                        .el("nextCondLst")
                        .with_child(slide_condition("onNext")),
                ),
        );
    }
    for sequence in others {
        root_children = root_children.with_child(sequence);
    }
    let mut timing = builder.el("timing").with_child(
        builder.el("tnLst").with_child(
            builder.el("par").with_child(
                builder
                    .el("cTn")
                    .with_attribute("id", "1")
                    .with_attribute("dur", "indefinite")
                    .with_attribute("restart", "never")
                    .with_attribute("nodeType", "tmRoot")
                    .with_child(root_children),
            ),
        ),
    );
    if !entries.is_empty() {
        let mut list = builder.el("bldLst");
        for entry in entries {
            list = list.with_child(entry);
        }
        timing = timing.with_child(list);
    }
    if let Some(extensions) = source.as_ref().and_then(|timing| timing.child("extLst")) {
        timing = timing.with_child(extensions.clone());
    }
    match position {
        Some(position) => root.children[position] = XmlNode::Element(timing),
        None => {
            let at = insert_position(root, &["cSld", "clrMapOvr", "transition"]);
            root.children.insert(at, XmlNode::Element(timing));
        }
    }
}

fn set_node_delay(node: &mut XmlElement, delay: u32, p: &dyn Fn(&str) -> String) {
    let conditions = match node.child_mut("stCondLst") {
        Some(conditions) => conditions,
        None => {
            node.children
                .insert(0, XmlNode::Element(element(p("stCondLst"))));
            node.child_mut("stCondLst").unwrap()
        }
    };
    match conditions.child_mut("cond") {
        Some(condition) => condition.set_attribute("delay", delay.to_string()),
        None => conditions.children.push(XmlNode::Element(
            element(p("cond")).with_attribute("delay", delay.to_string()),
        )),
    }
}
