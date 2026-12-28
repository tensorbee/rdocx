//! Deterministic allocation and serialization of tagged PDF structure.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use oxml_layout::{DocumentStructure, PageFrame, PositionedElement, StructureId, StructureRole};
use pdf_writer::types::{StructRole, TableHeaderScope};
use pdf_writer::{Finish, Name, Pdf, Ref, TextStr};

#[derive(Debug, Clone, Copy)]
struct MarkOccurrence {
    page_index: usize,
    mcid: i32,
    leaf_order: usize,
}

#[derive(Debug, Clone, Copy)]
enum StructureKid {
    Element(Ref),
    MarkedContent(MarkOccurrence),
}

pub(crate) struct FormTag {
    pub reference: Ref,
    pub annotation: Ref,
    pub page: usize,
    pub leaf_order: usize,
    pub owner: Option<StructureId>,
    pub alt: Option<String>,
}

pub(crate) struct PreparedStructure<'a> {
    structure: &'a DocumentStructure,
    pub(crate) root_ref: Ref,
    node_refs: BTreeMap<StructureId, Ref>,
    list_body_refs: BTreeMap<StructureId, Ref>,
    parents: HashMap<StructureId, StructureId>,
    routed_list_bodies: BTreeSet<StructureId>,
    page_parent_refs: Vec<Ref>,
    occurrences: BTreeMap<StructureId, Vec<MarkOccurrence>>,
    form_tags: Vec<FormTag>,
}

impl<'a> PreparedStructure<'a> {
    pub(crate) fn new(
        structure: &'a DocumentStructure,
        pages: &[std::sync::Arc<PageFrame>],
        alloc: &mut impl FnMut() -> Ref,
    ) -> Option<Self> {
        if !valid_structure(structure, pages) {
            return None;
        }
        let root_ref = alloc();
        let node_refs = structure
            .nodes
            .iter()
            .map(|node| (node.id, alloc()))
            .collect();
        let list_body_refs = structure
            .nodes
            .iter()
            .filter(|node| node.role == StructureRole::ListItem)
            .map(|node| (node.id, alloc()))
            .collect();
        let page_parent_refs = pages.iter().map(|_| alloc()).collect();
        let mut occurrences = BTreeMap::new();
        for (page_index, page) in pages.iter().enumerate() {
            let mut mcid = 0;
            collect_marks(
                &page.elements,
                page_index,
                &mut mcid,
                &mut 0,
                &mut occurrences,
            );
        }
        Some(Self {
            structure,
            root_ref,
            node_refs,
            list_body_refs,
            parents: parent_map(structure),
            routed_list_bodies: BTreeSet::new(),
            page_parent_refs,
            occurrences,
            form_tags: Vec::new(),
        })
    }

    pub(crate) fn node_ref(&self, id: StructureId) -> Option<Ref> {
        self.node_refs.get(&id).copied()
    }

    pub(crate) fn role_name(&self, id: StructureId) -> Option<&'static [u8]> {
        if self.routed_list_bodies.contains(&id) {
            Some(b"LBody")
        } else {
            self.structure.node(id).map(|node| role_name(node.role))
        }
    }

    fn content_ref(&self, owner: StructureId) -> Option<Ref> {
        self.list_body_refs
            .get(&owner)
            .copied()
            .or_else(|| self.node_ref(owner))
    }

    pub(crate) fn add_form(&mut self, tag: FormTag) -> i32 {
        let mut owner = tag.owner;
        while let Some(id) = owner {
            if self.list_body_refs.contains_key(&id) {
                self.routed_list_bodies.insert(id);
            }
            owner = self.parents.get(&id).copied();
        }
        let key = self.page_parent_refs.len() + self.form_tags.len();
        self.form_tags.push(tag);
        key as i32
    }

    pub(crate) fn write(&self, pdf: &mut Pdf, page_ids: &[Ref]) {
        let Some(document_ref) = self.node_ref(self.structure.root) else {
            return;
        };

        {
            let mut root = pdf.indirect(self.root_ref).dict();
            root.pair(Name(b"Type"), Name(b"StructTreeRoot"));
            root.pair(Name(b"K"), document_ref);
            root.pair(
                Name(b"ParentTreeNextKey"),
                (self.page_parent_refs.len() + self.form_tags.len()) as i32,
            );
            let mut parent_tree = root.insert(Name(b"ParentTree")).dict();
            let mut nums = parent_tree.insert(Name(b"Nums")).array();
            for (page_index, parent_ref) in self.page_parent_refs.iter().enumerate() {
                nums.item(page_index as i32);
                nums.item(*parent_ref);
            }
            for (index, form) in self.form_tags.iter().enumerate() {
                nums.item((self.page_parent_refs.len() + index) as i32);
                nums.item(form.reference);
            }
            nums.finish();
            parent_tree.finish();
            root.finish();
        }

        for node in &self.structure.nodes {
            let Some(node_ref) = self.node_ref(node.id) else {
                continue;
            };
            let parent_ref = self
                .parents
                .get(&node.id)
                .and_then(|&parent| self.content_ref(parent))
                .unwrap_or(self.root_ref);
            let mut element = pdf.struct_element(node_ref);
            element.kind(pdf_role(node.role));
            element.parent(parent_ref);
            if let Some(alt) = node.alternate_text.as_deref() {
                element.alt(TextStr(alt));
            }
            if node.role == StructureRole::TableHeaderCell {
                let mut attributes = element.attributes();
                attributes.push().table().scope(TableHeaderScope::Column);
                attributes.finish();
            }
            let marks = self.occurrences.get(&node.id);
            let forms_here = self
                .form_tags
                .iter()
                .any(|form| form.owner.unwrap_or(self.structure.root) == node.id);
            let has_content = !node.children.is_empty()
                || marks.is_some_and(|marks| !marks.is_empty())
                || forms_here;
            let body_ref = self.list_body_refs.get(&node.id).copied();
            let routed = self.routed_list_bodies.contains(&node.id);
            if has_content || routed {
                let mut children = element.children();
                if let Some(body_ref) = body_ref {
                    children.struct_element(body_ref);
                    if !routed {
                        write_kids(
                            &mut children,
                            marks
                                .into_iter()
                                .flatten()
                                .copied()
                                .map(StructureKid::MarkedContent),
                            page_ids,
                        );
                    }
                } else {
                    write_kids(&mut children, self.ordered_kids(node.id), page_ids);
                }
                children.finish();
            }
            element.finish();

            if let Some(body_ref) = body_ref {
                let mut body = pdf.struct_element(body_ref);
                body.kind(StructRole::LBody);
                body.parent(node_ref);
                if routed && has_content {
                    write_kids(&mut body.children(), self.ordered_kids(node.id), page_ids);
                } else if !node.children.is_empty() {
                    let mut children = body.children();
                    for child in &node.children {
                        if let Some(child_ref) = self.node_ref(*child) {
                            children.struct_element(child_ref);
                        }
                    }
                    children.finish();
                }
                body.finish();
            }
        }

        for form in &self.form_tags {
            let owner = form.owner.unwrap_or(self.structure.root);
            let parent = self.content_ref(owner).unwrap_or(document_ref);
            let mut element = pdf.struct_element(form.reference);
            element
                .kind(StructRole::Form)
                .parent(parent)
                .page(page_ids[form.page]);
            if let Some(alt) = &form.alt {
                element.alt(TextStr(alt));
            }
            element
                .object_child()
                .page(page_ids[form.page])
                .object(form.annotation);
        }

        for (page_index, parent_ref) in self.page_parent_refs.iter().enumerate() {
            let mut by_mcid = Vec::new();
            for (&id, marks) in &self.occurrences {
                let reference = if self.routed_list_bodies.contains(&id) {
                    self.content_ref(id)
                } else {
                    self.node_ref(id)
                };
                if let Some(reference) = reference {
                    for mark in marks.iter().filter(|mark| mark.page_index == page_index) {
                        by_mcid.push((mark.mcid, reference));
                    }
                }
            }
            by_mcid.sort_unstable_by_key(|(mcid, _)| *mcid);
            let mut array = pdf.indirect(*parent_ref).array();
            for (_, reference) in by_mcid {
                array.item(reference);
            }
            array.finish();
        }
    }

    fn ordered_kids(&self, id: StructureId) -> Vec<StructureKid> {
        let Some(node) = self.structure.node(id) else {
            return Vec::new();
        };
        let marks = self.occurrences.get(&id).map_or(&[][..], Vec::as_slice);
        let mut kids: Vec<_> = node
            .children
            .iter()
            .filter_map(|&child| {
                let reference = self.node_ref(child)?;
                Some((
                    self.first_occurrence(child)
                        .unwrap_or((usize::MAX, usize::MAX)),
                    StructureKid::Element(reference),
                ))
            })
            .collect();
        kids.extend(
            marks
                .iter()
                .copied()
                .map(|mark| (self.mark_order(mark), StructureKid::MarkedContent(mark))),
        );
        if !marks.is_empty() {
            kids.sort_by_key(|&(order, _)| order);
        }
        let mut forms: Vec<_> = self
            .form_tags
            .iter()
            .filter(|form| form.owner.unwrap_or(self.structure.root) == id)
            .map(|form| {
                (
                    (form.page, form.leaf_order),
                    StructureKid::Element(form.reference),
                )
            })
            .collect();
        forms.sort_by_key(|&(order, _)| order);
        let mut forms = forms.into_iter().peekable();
        let mut combined = Vec::with_capacity(kids.len() + forms.len());
        for (order, kid) in kids {
            while forms
                .peek()
                .is_some_and(|&(form_order, _)| form_order <= order)
            {
                combined.extend(forms.next().map(|(_, form)| form));
            }
            combined.push(kid);
        }
        combined.extend(forms.map(|(_, form)| form));
        combined
    }

    fn mark_order(&self, mark: MarkOccurrence) -> (usize, usize) {
        (
            mark.page_index,
            if self.form_tags.is_empty() {
                mark.mcid as usize
            } else {
                mark.leaf_order
            },
        )
    }

    fn first_occurrence(&self, id: StructureId) -> Option<(usize, usize)> {
        self.structure.node(id)?;
        let mut best: Option<(usize, usize)> = None;
        let mut visited = std::collections::HashSet::new();
        let mut stack = vec![id];
        while let Some(current) = stack.pop() {
            if !visited.insert(current) {
                continue;
            }
            let Some(node) = self.structure.node(current) else {
                continue;
            };
            if let Some(mark) = self
                .occurrences
                .get(&current)
                .and_then(|marks| marks.first())
            {
                let ord = self.mark_order(*mark);
                best = Some(best.map_or(ord, |prev| prev.min(ord)));
            }
            for form in &self.form_tags {
                if form.owner.unwrap_or(self.structure.root) == current {
                    let ord = (form.page, form.leaf_order);
                    best = Some(best.map_or(ord, |prev| prev.min(ord)));
                }
            }
            stack.extend(node.children.iter().copied());
        }
        best
    }
}

fn write_kids(
    children: &mut pdf_writer::writers::StructChildren<'_>,
    kids: impl IntoIterator<Item = StructureKid>,
    page_ids: &[Ref],
) {
    for kid in kids {
        match kid {
            StructureKid::Element(reference) => {
                children.struct_element(reference);
            }
            StructureKid::MarkedContent(mark) => {
                if let Some(&page_ref) = page_ids.get(mark.page_index) {
                    children
                        .marked_content_ref()
                        .page(page_ref)
                        .marked_content_id(mark.mcid);
                }
            }
        }
    }
}

pub(crate) fn valid_structure(
    structure: &DocumentStructure,
    pages: &[std::sync::Arc<PageFrame>],
) -> bool {
    if structure.nodes.is_empty()
        || structure
            .nodes
            .iter()
            .enumerate()
            .any(|(index, node)| node.id.get() as usize != index + 1)
        || structure
            .node(structure.root)
            .is_none_or(|root| root.role != StructureRole::Document)
    {
        return false;
    }

    let mut parents = HashMap::new();
    for node in &structure.nodes {
        for child in &node.children {
            if structure.node(*child).is_none() || parents.insert(*child, node.id).is_some() {
                return false;
            }
        }
    }
    if parents.contains_key(&structure.root)
        || structure
            .nodes
            .iter()
            .any(|node| node.id != structure.root && !parents.contains_key(&node.id))
    {
        return false;
    }

    let mut seen = std::collections::HashSet::new();
    let mut stack = vec![structure.root];
    while let Some(id) = stack.pop() {
        if !seen.insert(id) {
            return false;
        }
        let Some(node) = structure.node(id) else {
            return false;
        };
        stack.extend(node.children.iter().copied());
    }
    if seen.len() != structure.nodes.len() {
        return false;
    }

    pages
        .iter()
        .all(|page| marked_ids_exist(&page.elements, structure))
}

fn marked_ids_exist(elements: &[PositionedElement], structure: &DocumentStructure) -> bool {
    elements.iter().all(|element| match element {
        PositionedElement::MarkedContent {
            structure: Some(id),
            children,
        } => structure.node(*id).is_some() && marked_ids_exist(children, structure),
        PositionedElement::MarkedContent { children, .. }
        | PositionedElement::Group(oxml_layout::GroupElement { children, .. }) => {
            marked_ids_exist(children, structure)
        }
        _ => true,
    })
}

fn collect_marks(
    elements: &[PositionedElement],
    page_index: usize,
    next_mcid: &mut i32,
    leaf_order: &mut usize,
    occurrences: &mut BTreeMap<StructureId, Vec<MarkOccurrence>>,
) {
    for element in elements {
        match element {
            PositionedElement::MarkedContent {
                structure: Some(id),
                children,
            } if has_content_stream_output(children) => {
                occurrences.entry(*id).or_default().push(MarkOccurrence {
                    page_index,
                    mcid: *next_mcid,
                    leaf_order: *leaf_order,
                });
                *next_mcid += 1;
                collect_marks(children, page_index, next_mcid, leaf_order, occurrences);
            }
            PositionedElement::MarkedContent { children, .. }
            | PositionedElement::Group(oxml_layout::GroupElement { children, .. }) => {
                collect_marks(children, page_index, next_mcid, leaf_order, occurrences);
            }
            _ => *leaf_order += 1,
        }
    }
}

pub(crate) fn has_marked_content(elements: &[PositionedElement]) -> bool {
    elements.iter().any(|element| match element {
        PositionedElement::MarkedContent {
            structure,
            children,
        } => {
            structure.is_some() && has_content_stream_output(children)
                || has_marked_content(children)
        }
        PositionedElement::Group(group) => has_marked_content(&group.children),
        _ => false,
    })
}

pub(crate) fn has_content_stream_output(elements: &[PositionedElement]) -> bool {
    elements.iter().any(|element| match element {
        PositionedElement::Text(run) => !(run.text.is_empty() && run.glyph_ids.is_empty()),
        PositionedElement::MultilingualText(run) => {
            !(run.logical_text.is_empty() && run.glyph_ids.is_empty())
        }
        PositionedElement::LinkAnnotation { .. } => false,
        PositionedElement::Group(group) => {
            has_content_stream_output(&group.children)
                || group
                    .effects
                    .iter()
                    .any(|e| matches!(e, oxml_layout::Effect::GaussianRectShadow { .. }))
        }
        PositionedElement::MarkedContent { children, .. } => has_content_stream_output(children),
        _ => true,
    })
}

fn parent_map(structure: &DocumentStructure) -> HashMap<StructureId, StructureId> {
    structure
        .nodes
        .iter()
        .flat_map(|node| node.children.iter().map(move |child| (*child, node.id)))
        .collect()
}

pub(crate) fn role_name(role: StructureRole) -> &'static [u8] {
    match role {
        StructureRole::Document => b"Document",
        StructureRole::Paragraph => b"P",
        StructureRole::Heading(1) => b"H1",
        StructureRole::Heading(2) => b"H2",
        StructureRole::Heading(3) => b"H3",
        StructureRole::Heading(4) => b"H4",
        StructureRole::Heading(5) => b"H5",
        StructureRole::Heading(_) => b"H6",
        StructureRole::List => b"L",
        StructureRole::ListItem => b"LI",
        StructureRole::Table => b"Table",
        StructureRole::TableRow => b"TR",
        StructureRole::TableHeaderCell => b"TH",
        StructureRole::TableCell => b"TD",
        StructureRole::Figure => b"Figure",
        _ => b"Span",
    }
}

fn pdf_role(role: StructureRole) -> StructRole {
    match role {
        StructureRole::Document => StructRole::Document,
        StructureRole::Paragraph => StructRole::P,
        StructureRole::Heading(1) => StructRole::H1,
        StructureRole::Heading(2) => StructRole::H2,
        StructureRole::Heading(3) => StructRole::H3,
        StructureRole::Heading(4) => StructRole::H4,
        StructureRole::Heading(5) => StructRole::H5,
        StructureRole::Heading(_) => StructRole::H6,
        StructureRole::List => StructRole::L,
        StructureRole::ListItem => StructRole::LI,
        StructureRole::Table => StructRole::Table,
        StructureRole::TableRow => StructRole::TR,
        StructureRole::TableHeaderCell => StructRole::TH,
        StructureRole::TableCell => StructRole::TD,
        StructureRole::Figure => StructRole::Figure,
        _ => StructRole::Span,
    }
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use oxml_layout::{Color, Rect};

    use super::*;

    fn id(value: u32) -> StructureId {
        StructureId::new(value).expect("non-zero structure id")
    }

    fn paint() -> PositionedElement {
        PositionedElement::FilledRect {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 1.0,
                height: 1.0,
            },
            color: Color::BLACK,
        }
    }

    #[test]
    fn structure_kids_follow_marked_content_document_order() {
        let paragraph = id(2);
        let figure = id(3);
        let structure = DocumentStructure {
            root: id(1),
            nodes: vec![
                oxml_layout::StructureNode {
                    id: id(1),
                    role: StructureRole::Document,
                    children: vec![paragraph],
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: paragraph,
                    role: StructureRole::Paragraph,
                    children: vec![figure],
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: figure,
                    role: StructureRole::Figure,
                    children: Vec::new(),
                    alternate_text: Some("chart".to_owned()),
                },
            ],
        };
        let page = PageFrame::new(
            1,
            10.0,
            10.0,
            vec![
                PositionedElement::MarkedContent {
                    structure: Some(paragraph),
                    children: vec![paint()],
                },
                PositionedElement::MarkedContent {
                    structure: Some(figure),
                    children: vec![paint()],
                },
                PositionedElement::MarkedContent {
                    structure: Some(paragraph),
                    children: vec![paint()],
                },
            ],
        );
        let mut next_ref = 0;
        let prepared = PreparedStructure::new(&structure, &[Arc::new(page)], &mut || {
            next_ref += 1;
            Ref::new(next_ref)
        })
        .expect("valid structure");

        let kids = prepared.ordered_kids(paragraph);
        assert!(matches!(
            kids.as_slice(),
            [
                StructureKid::MarkedContent(MarkOccurrence { mcid: 0, .. }),
                StructureKid::Element(_),
                StructureKid::MarkedContent(MarkOccurrence { mcid: 2, .. })
            ]
        ));
    }

    #[test]
    fn empty_marked_content_does_not_allocate_an_mcid() {
        let paragraph = id(2);
        let structure = DocumentStructure {
            root: id(1),
            nodes: vec![
                oxml_layout::StructureNode {
                    id: id(1),
                    role: StructureRole::Document,
                    children: vec![paragraph],
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: paragraph,
                    role: StructureRole::Paragraph,
                    children: Vec::new(),
                    alternate_text: None,
                },
            ],
        };
        let page = PageFrame::new(
            1,
            10.0,
            10.0,
            vec![PositionedElement::MarkedContent {
                structure: Some(paragraph),
                children: Vec::new(),
            }],
        );
        let mut next_ref = 0;
        let prepared = PreparedStructure::new(&structure, &[Arc::new(page)], &mut || {
            next_ref += 1;
            Ref::new(next_ref)
        })
        .expect("valid structure");

        assert!(!prepared.occurrences.contains_key(&paragraph));
    }

    #[test]
    fn contentless_nodes_keep_semantic_source_order() {
        let empty = id(2);
        let visible = id(3);
        let structure = DocumentStructure {
            root: id(1),
            nodes: vec![
                oxml_layout::StructureNode {
                    id: id(1),
                    role: StructureRole::Document,
                    children: vec![empty, visible],
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: empty,
                    role: StructureRole::Paragraph,
                    children: Vec::new(),
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: visible,
                    role: StructureRole::Paragraph,
                    children: Vec::new(),
                    alternate_text: None,
                },
            ],
        };
        let page = PageFrame::new(
            1,
            10.0,
            10.0,
            vec![PositionedElement::MarkedContent {
                structure: Some(visible),
                children: vec![paint()],
            }],
        );
        let mut next_ref = 0;
        let prepared = PreparedStructure::new(&structure, &[Arc::new(page)], &mut || {
            next_ref += 1;
            Ref::new(next_ref)
        })
        .expect("valid structure");

        let kids = prepared.ordered_kids(structure.root);
        assert!(matches!(
            kids.as_slice(),
            [StructureKid::Element(first), StructureKid::Element(second)]
                if *first == prepared.node_ref(empty).unwrap()
                    && *second == prepared.node_ref(visible).unwrap()
        ));
    }

    #[test]
    fn invalid_public_structure_graph_is_rejected() {
        let structure = DocumentStructure {
            root: id(1),
            nodes: vec![
                oxml_layout::StructureNode {
                    id: id(1),
                    role: StructureRole::Document,
                    children: vec![id(2)],
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: id(2),
                    role: StructureRole::Paragraph,
                    children: vec![id(1)],
                    alternate_text: None,
                },
            ],
        };
        let mut next_ref = 0;
        let prepared = PreparedStructure::new(&structure, &[], &mut || {
            next_ref += 1;
            Ref::new(next_ref)
        });

        assert!(prepared.is_none());
    }

    #[test]
    fn fx507_first_occurrence_handles_deep_structure_chain_iteratively() {
        let depth = 2_000u32;
        let mut nodes = Vec::with_capacity(depth as usize);
        for i in 1..=depth {
            nodes.push(oxml_layout::StructureNode {
                id: id(i),
                role: if i == 1 {
                    StructureRole::Document
                } else {
                    StructureRole::Paragraph
                },
                children: if i < depth {
                    vec![id(i + 1)]
                } else {
                    Vec::new()
                },
                alternate_text: None,
            });
        }
        let structure = DocumentStructure { root: id(1), nodes };
        let leaf_page = std::sync::Arc::new(oxml_layout::PageFrame::new(
            1,
            100.0,
            100.0,
            vec![PositionedElement::MarkedContent {
                structure: Some(id(depth)),
                children: vec![PositionedElement::FilledRect {
                    rect: oxml_layout::Rect {
                        x: 0.0,
                        y: 0.0,
                        width: 10.0,
                        height: 10.0,
                    },
                    color: oxml_layout::Color::BLACK,
                }],
            }],
        ));
        let mut next_ref = 0;
        let prepared = PreparedStructure::new(&structure, &[leaf_page], &mut || {
            next_ref += 1;
            Ref::new(next_ref)
        })
        .expect("deep valid structure prepares without recursion overflow");
        assert_eq!(prepared.first_occurrence(id(1)), Some((0, 0)));
        assert_eq!(prepared.first_occurrence(id(depth + 1)), None);

        // Branching minimum-order parity: earlier mark on second child wins over later mark on first.
        let branch_structure = DocumentStructure {
            root: id(1),
            nodes: vec![
                oxml_layout::StructureNode {
                    id: id(1),
                    role: StructureRole::Document,
                    children: vec![id(2), id(3)],
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: id(2),
                    role: StructureRole::Paragraph,
                    children: Vec::new(),
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: id(3),
                    role: StructureRole::Paragraph,
                    children: Vec::new(),
                    alternate_text: None,
                },
            ],
        };
        let make_mark = |sid: StructureId| PositionedElement::MarkedContent {
            structure: Some(sid),
            children: vec![PositionedElement::FilledRect {
                rect: oxml_layout::Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 5.0,
                    height: 5.0,
                },
                color: oxml_layout::Color::BLACK,
            }],
        };
        let p0 = std::sync::Arc::new(oxml_layout::PageFrame::new(
            1,
            100.0,
            100.0,
            vec![make_mark(id(3))],
        ));
        let p1 = std::sync::Arc::new(oxml_layout::PageFrame::new(
            2,
            100.0,
            100.0,
            vec![make_mark(id(2))],
        ));
        let mut next_ref = 0;
        let branch_prepared = PreparedStructure::new(&branch_structure, &[p0, p1], &mut || {
            next_ref += 1;
            Ref::new(next_ref)
        })
        .unwrap();
        assert_eq!(branch_prepared.first_occurrence(id(1)), Some((0, 0)));
        assert_eq!(branch_prepared.first_occurrence(id(2)), Some((1, 0)));
        assert_eq!(branch_prepared.first_occurrence(id(3)), Some((0, 0)));

        // Direct cycle protection in `first_occurrence`: visited set terminates cleanly.
        let cyclic_doc = DocumentStructure {
            root: id(1),
            nodes: vec![
                oxml_layout::StructureNode {
                    id: id(1),
                    role: StructureRole::Document,
                    children: vec![id(2)],
                    alternate_text: None,
                },
                oxml_layout::StructureNode {
                    id: id(2),
                    role: StructureRole::Paragraph,
                    children: vec![id(1)],
                    alternate_text: None,
                },
            ],
        };
        let cyclic = PreparedStructure {
            structure: &cyclic_doc,
            root_ref: Ref::new(1),
            node_refs: BTreeMap::new(),
            list_body_refs: BTreeMap::new(),
            parents: HashMap::new(),
            routed_list_bodies: BTreeSet::new(),
            page_parent_refs: Vec::new(),
            occurrences: BTreeMap::new(),
            form_tags: Vec::new(),
        };
        assert_eq!(cyclic.first_occurrence(id(1)), None);
    }
}
