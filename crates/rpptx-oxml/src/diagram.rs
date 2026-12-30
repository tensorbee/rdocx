//! PowerPoint diagram relationship payloads and compatibility exports.

use std::collections::HashMap;

use oxml_core::OxmlError;
use oxml_drawing::diagram::read_part_root_and_children;
use oxml_drawing::namespace::NamespaceBindings;
use quick_xml::events::BytesStart;

use crate::namespace::R_NS;
use crate::relmap::rewrite_exact_rel_ids_with_namespaces;

pub use oxml_drawing::diagram::{
    CT_DiagramColorsDefinition, CT_DiagramData, CT_DiagramDrawing, CT_DiagramLayoutDefinition,
    CT_DiagramStyleDefinition, DGM_NS, DiagramColorLabel, DiagramColorRenderLabel,
    DiagramColorRenderProjection, DiagramConnection, DiagramConnectionKind, DiagramLayoutFamily,
    DiagramPoint, DiagramPointKind, DiagramRenderInstruction, DiagramRenderInstructionKind,
    DiagramRenderProjection, DiagramShapeStyle, DiagramStyleLabel,
};

type Result<T> = std::result::Result<T, OxmlError>;

/// Relationship identifiers carried by a `dgm:relIds` graphic payload.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DiagramRelationshipIds {
    pub data: String,
    pub layout: String,
    pub style: String,
    pub colors: String,
    pub drawing: Option<String>,
    raw_xml: Vec<u8>,
    inherited_namespaces: Vec<(String, String)>,
}

impl DiagramRelationshipIds {
    /// Parses a self-contained `dgm:relIds` element.
    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        Self::from_xml_with_namespaces(xml, &[])
    }

    pub(crate) fn from_xml_with_namespaces(
        xml: &[u8],
        inherited: &[(String, String)],
    ) -> Result<Self> {
        let inherited_bindings = NamespaceBindings::from_entries(inherited);
        let (start, _, _) =
            read_part_root_and_children(xml, b"relIds", Some(DGM_NS), &inherited_bindings)?;
        let namespaces = inherited_bindings.with_start(&start)?;
        let data = relationship_attribute(&start, &namespaces, b"dm")?;
        let layout = relationship_attribute(&start, &namespaces, b"lo")?;
        let style = relationship_attribute(&start, &namespaces, b"qs")?;
        let colors = relationship_attribute(&start, &namespaces, b"cs")?;
        Ok(Self {
            data,
            layout,
            style,
            colors,
            drawing: None,
            raw_xml: xml.to_vec(),
            inherited_namespaces: inherited.to_vec(),
        })
    }

    /// Returns the preserved relationship payload bytes.
    pub fn to_xml(&self) -> Vec<u8> {
        self.raw_xml.clone()
    }

    /// Rewrites relationship ids after a relationship scope is copied.
    pub fn remap(&mut self, mapping: &HashMap<String, String>) -> Result<()> {
        self.raw_xml = rewrite_exact_rel_ids_with_namespaces(
            &self.raw_xml,
            mapping,
            &self.inherited_namespaces,
        )?;
        for value in [
            &mut self.data,
            &mut self.layout,
            &mut self.style,
            &mut self.colors,
        ] {
            if let Some(replacement) = mapping.get(value) {
                *value = replacement.clone();
            }
        }
        if let Some(value) = &mut self.drawing
            && let Some(replacement) = mapping.get(value)
        {
            *value = replacement.clone();
        }
        Ok(())
    }
}

fn relationship_attribute(
    start: &BytesStart<'_>,
    namespaces: &NamespaceBindings,
    local: &[u8],
) -> Result<String> {
    optional_relationship_attribute(start, namespaces, local)?
        .ok_or_else(|| missing(&format!("r:{}", String::from_utf8_lossy(local))))
}

fn optional_relationship_attribute(
    start: &BytesStart<'_>,
    namespaces: &NamespaceBindings,
    local: &[u8],
) -> Result<Option<String>> {
    for attribute in start.attributes() {
        let attribute = attribute?;
        if local_name(attribute.key.as_ref()) == local
            && namespaces.attribute_uri(attribute.key.as_ref()) == Some(R_NS)
        {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(
                        quick_xml::XmlVersion::Implicit1_0,
                        start.decoder(),
                    )?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

fn local_name(name: &[u8]) -> &[u8] {
    name.rsplit(|byte| *byte == b':').next().unwrap_or(name)
}

fn missing(name: &str) -> OxmlError {
    OxmlError::MissingElement(name.to_owned())
}
