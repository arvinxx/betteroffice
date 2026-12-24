//! `p14:sectionLst`, the named slide groups in `presentation.xml`.

use std::collections::HashMap;

use crate::model::Section;
use crate::write::SectionWrite;
use crate::xml::{XmlElement, XmlNode};

const SECTION_LIST_URI: &str = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";
const POWERPOINT_2010_NS: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";

fn is_section_extension(element: &XmlElement) -> bool {
    element
        .attribute("uri")
        .is_some_and(|uri| uri.eq_ignore_ascii_case(SECTION_LIST_URI))
}

pub(crate) fn parse_sections(root: &XmlElement) -> Vec<Section> {
    let Some(list) = root
        .child("extLst")
        .into_iter()
        .flat_map(XmlElement::child_elements)
        .find(|extension| is_section_extension(extension))
        .and_then(|extension| extension.child("sectionLst"))
    else {
        return Vec::new();
    };
    list.children_named("section")
        .map(|section| Section {
            id: section.attribute("id").unwrap_or_default().to_owned(),
            name: section.attribute("name").unwrap_or_default().to_owned(),
            slide_ids: section
                .child("sldIdLst")
                .into_iter()
                .flat_map(|slides| slides.children_named("sldId"))
                .filter_map(|slide| slide.attribute("id")?.parse().ok())
                .collect(),
        })
        .collect()
}

/// Rewrites the section list, keeping unmodeled markup of sections that stay.
pub(crate) fn write_sections(
    root: &mut XmlElement,
    sections: &[SectionWrite],
    slide_ids: &[u32],
    extension_list_name: &str,
    extension_name: &str,
) {
    if sections.is_empty() {
        let Some(extensions) = root.child_mut("extLst") else {
            return;
        };
        extensions.children.retain(
            |child| !matches!(child, XmlNode::Element(element) if is_section_extension(element)),
        );
        if extensions.child_elements().next().is_none() {
            root.children.retain(
                |child| !matches!(child, XmlNode::Element(element) if element.local_name() == "extLst"),
            );
        }
        return;
    }
    if root.child("extLst").is_none() {
        root.children
            .push(XmlNode::Element(XmlElement::new(extension_list_name)));
    }
    let extensions = root.child_mut("extLst").expect("extension list");
    let position = extensions.children.iter().position(
        |child| matches!(child, XmlNode::Element(element) if is_section_extension(element)),
    );
    let position = position.unwrap_or_else(|| {
        extensions.children.insert(
            0,
            XmlNode::Element(
                XmlElement::new(extension_name).with_attribute("uri", SECTION_LIST_URI),
            ),
        );
        0
    });
    let XmlNode::Element(extension) = &mut extensions.children[position] else {
        return;
    };
    if extension.child("sectionLst").is_none() {
        extension.children = vec![XmlNode::Element(
            XmlElement::new("p14:sectionLst").with_attribute("xmlns:p14", POWERPOINT_2010_NS),
        )];
    }
    let list = extension.child_mut("sectionLst").expect("section list");
    let prefix = list
        .name
        .rsplit_once(':')
        .map(|(prefix, _)| format!("{prefix}:"))
        .unwrap_or_default();
    let mut existing: HashMap<String, XmlElement> = std::mem::take(&mut list.children)
        .into_iter()
        .filter_map(|child| match child {
            XmlNode::Element(element) if element.local_name() == "section" => {
                Some((element.attribute("id")?.to_owned(), element))
            }
            _ => None,
        })
        .collect();
    for section in sections {
        let mut element = existing
            .remove(&section.id)
            .unwrap_or_else(|| XmlElement::new(format!("{prefix}section")));
        element.set_attribute("name", section.name.clone());
        element.set_attribute("id", section.id.clone());
        element.children.retain(
            |child| matches!(child, XmlNode::Element(child) if child.local_name() != "sldIdLst"),
        );
        let mut slides = XmlElement::new(format!("{prefix}sldIdLst"));
        for id in section
            .slides
            .iter()
            .filter_map(|index| slide_ids.get(*index))
        {
            slides = slides.with_child(
                XmlElement::new(format!("{prefix}sldId")).with_attribute("id", id.to_string()),
            );
        }
        element.children.insert(0, XmlNode::Element(slides));
        list.children.push(XmlNode::Element(element));
    }
}
