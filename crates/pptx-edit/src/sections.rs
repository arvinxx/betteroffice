//! Named slide groups. Membership lives beside the slide order and is
//! repaired against it on every read, so sections are always contiguous.

use std::collections::{HashMap, HashSet};

use pptx_parse::PptxPackage;
use yrs::{Array, Map, ReadTxn, Transact, TransactionMut};

use crate::comments::derived_guid;
use crate::deck::{
    live_slide_ids, map_string, remove_slide_entries, required_map, required_order,
    seeded_slide_id, slide_insert_position,
};
use crate::{DeckSection, DeckSession, EditCtx, EditError, EditResult, META, SectionDraft};

pub(crate) const SECTIONS: &str = "sectionsJson";

pub(crate) fn live_sections<T: ReadTxn>(
    txn: &T,
    package: &PptxPackage,
) -> EditResult<Vec<DeckSection>> {
    let sections = match map_string(&required_map(txn, META)?, txn, SECTIONS) {
        Some(json) => serde_json::from_str(&json)
            .map_err(|error| EditError::InvalidState(format!("invalid sections: {error}")))?,
        None => source_sections(package),
    };
    if sections.is_empty() {
        return Ok(sections);
    }
    Ok(normalized(sections, &live_slide_ids(txn)?))
}

pub(crate) fn package_sections(package: &PptxPackage) -> Vec<DeckSection> {
    normalized(source_sections(package), &source_slide_ids(package))
}

fn source_slide_ids(package: &PptxPackage) -> Vec<String> {
    package
        .presentation
        .slides
        .iter()
        .enumerate()
        .map(|(index, slide)| seeded_slide_id(index, slide.id))
        .collect()
}

fn source_sections(package: &PptxPackage) -> Vec<DeckSection> {
    let presentation = &package.presentation;
    let slides: HashMap<u32, String> = presentation
        .slides
        .iter()
        .map(|slide| slide.id)
        .zip(source_slide_ids(package))
        .collect();
    let mut ids = HashSet::new();
    presentation
        .sections
        .iter()
        .enumerate()
        .map(|(index, section)| {
            let id = if is_guid(&section.id) && ids.insert(section.id.to_ascii_uppercase()) {
                section.id.clone()
            } else {
                derived_guid(&format!("section:{index}:{}", section.name))
            };
            DeckSection {
                id,
                name: section.name.clone(),
                slide_ids: section
                    .slide_ids
                    .iter()
                    .filter_map(|id| slides.get(id).cloned())
                    .collect(),
            }
        })
        .collect()
}

/// Fits membership to the slide order. Slides that break the section order or
/// belong nowhere join the section of the slide before them.
fn normalized(mut sections: Vec<DeckSection>, order: &[String]) -> Vec<DeckSection> {
    if sections.is_empty() {
        return sections;
    }
    let mut owners = HashMap::new();
    for (index, section) in sections.iter_mut().enumerate() {
        for id in std::mem::take(&mut section.slide_ids) {
            owners.entry(id).or_insert(index);
        }
    }
    let labels: Vec<Option<usize>> = order.iter().map(|id| owners.get(id).copied()).collect();
    let labelled: Vec<(usize, usize)> = labels
        .iter()
        .enumerate()
        .filter_map(|(at, label)| Some((at, (*label)?)))
        .collect();
    let values: Vec<usize> = labelled.iter().map(|(_, label)| *label).collect();
    let kept: HashMap<usize, usize> = longest_ordered_run(&values)
        .into_iter()
        .map(|index| labelled[index])
        .collect();
    let mut current = labelled
        .iter()
        .find_map(|(at, _)| kept.get(at).copied())
        .unwrap_or(0);
    for (at, id) in order.iter().enumerate() {
        current = kept.get(&at).copied().unwrap_or(current);
        sections[current].slide_ids.push(id.clone());
    }
    sections
}

/// Indexes of a longest non-decreasing subsequence.
fn longest_ordered_run(values: &[usize]) -> Vec<usize> {
    let mut tails: Vec<usize> = Vec::new();
    let mut previous = vec![None; values.len()];
    for (index, value) in values.iter().enumerate() {
        let at = tails.partition_point(|tail| values[*tail] <= *value);
        previous[index] = at.checked_sub(1).map(|at| tails[at]);
        if at == tails.len() {
            tails.push(index);
        } else {
            tails[at] = index;
        }
    }
    let mut run = Vec::with_capacity(tails.len());
    let mut next = tails.last().copied();
    while let Some(index) = next {
        run.push(index);
        next = previous[index];
    }
    run.reverse();
    run
}

/// The sections once a slide moves: it joins the section of the slide it displaces.
pub(crate) fn sections_after_move<T: ReadTxn>(
    txn: &T,
    package: &PptxPackage,
    slide_id: &str,
    from_index: u32,
    to_index: u32,
) -> EditResult<Option<Vec<DeckSection>>> {
    let mut sections = live_sections(txn, package)?;
    if sections.is_empty() {
        return Ok(None);
    }
    let order = live_slide_ids(txn)?;
    let displaced = &order[to_index as usize];
    for section in &mut sections {
        section.slide_ids.retain(|id| id != slide_id);
    }
    for section in &mut sections {
        if let Some(at) = section.slide_ids.iter().position(|id| id == displaced) {
            let at = at + usize::from(from_index < to_index);
            section.slide_ids.insert(at, slide_id.to_owned());
            break;
        }
    }
    Ok(Some(sections))
}

/// Makes the inferred section of a new slide explicit, so it survives its neighbours.
pub(crate) fn record_new_slide(
    txn: &mut TransactionMut<'_>,
    package: &PptxPackage,
) -> EditResult<()> {
    let sections = live_sections(txn, package)?;
    if sections.is_empty() {
        return Ok(());
    }
    store_sections(txn, &sections)
}

pub(crate) fn store_sections(
    txn: &mut TransactionMut<'_>,
    sections: &[DeckSection],
) -> EditResult<()> {
    let json =
        serde_json::to_string(sections).map_err(|error| EditError::Json(error.to_string()))?;
    required_map(txn, META)?.insert(txn, SECTIONS, json);
    Ok(())
}

fn is_guid(id: &str) -> bool {
    let Some(body) = id.strip_prefix('{').and_then(|id| id.strip_suffix('}')) else {
        return false;
    };
    let groups: Vec<&str> = body.split('-').collect();
    groups.iter().map(|group| group.len()).eq([8, 4, 4, 4, 12])
        && body
            .bytes()
            .all(|byte| byte == b'-' || byte.is_ascii_hexdigit())
}

impl DeckSession {
    pub fn sections(&self) -> EditResult<Vec<DeckSection>> {
        live_sections(&self.doc.transact(), &self.package)
    }

    /// Replaces every section in one undo step and orders slides to match.
    /// Each slide must be listed once; an empty list removes the sections.
    pub fn set_sections(
        &self,
        context: &EditCtx,
        drafts: &[SectionDraft],
    ) -> EditResult<Vec<DeckSection>> {
        let live = live_slide_ids(&self.doc.transact())?;
        let mut taken = HashSet::new();
        for draft in drafts {
            crate::model::validate_xml_text(&draft.name)?;
            if let Some(id) = &draft.id
                && (!is_guid(id) || !taken.insert(id.to_ascii_uppercase()))
            {
                return Err(EditError::InvalidSections(format!(
                    "{id:?} is not a unique section id"
                )));
            }
        }
        let target: Vec<&String> = drafts.iter().flat_map(|draft| &draft.slide_ids).collect();
        let known: HashMap<&String, usize> =
            live.iter().enumerate().map(|(at, id)| (id, at)).collect();
        if !drafts.is_empty() {
            let mut seen = HashSet::new();
            for id in &target {
                if !known.contains_key(id) {
                    return Err(EditError::SlideNotFound((*id).clone()));
                }
                if !seen.insert(id) {
                    return Err(EditError::InvalidSections(format!(
                        "slide {id:?} is listed twice"
                    )));
                }
            }
            if let Some(id) = live.iter().find(|id| !seen.contains(id)) {
                return Err(EditError::InvalidSections(format!(
                    "slide {id:?} is in no section"
                )));
            }
        }
        let sections: Vec<DeckSection> = drafts
            .iter()
            .map(|draft| DeckSection {
                id: draft
                    .id
                    .clone()
                    .unwrap_or_else(|| derived_guid(&self.next_id("section"))),
                name: draft.name.clone(),
                slide_ids: draft.slide_ids.clone(),
            })
            .collect();
        if sections == self.sections()? {
            return Ok(sections);
        }
        let positions: Vec<usize> = target.iter().map(|id| known[id]).collect();
        let kept: HashSet<usize> = longest_ordered_run(&positions).into_iter().collect();

        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        let order = required_order(&txn)?;
        let moved = |at: &usize| !kept.contains(at);
        for at in (0..target.len()).filter(moved) {
            remove_slide_entries(&order, &mut txn, target[at]);
        }
        for at in (0..target.len()).filter(moved) {
            let (position, _) = slide_insert_position(&order, &txn, at as u32)?;
            order.insert(&mut txn, position, target[at].as_str());
        }
        store_sections(&mut txn, &sections)?;
        drop(txn);
        self.automatic_undo_barrier();
        Ok(sections)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn section(name: &str, slides: &[&str]) -> DeckSection {
        DeckSection {
            id: name.into(),
            name: name.into(),
            slide_ids: slides.iter().map(|id| (*id).to_owned()).collect(),
        }
    }

    fn fit(sections: &[(&str, &[&str])], order: &[&str]) -> Vec<Vec<String>> {
        let sections = sections
            .iter()
            .map(|(name, slides)| section(name, slides))
            .collect();
        let order: Vec<String> = order.iter().map(|id| (*id).to_owned()).collect();
        normalized(sections, &order)
            .into_iter()
            .map(|section| section.slide_ids)
            .collect()
    }

    #[test]
    fn unlisted_slides_join_the_slide_before_them() {
        let sections: &[(&str, &[&str])] = &[("A", &["1", "2"]), ("B", &["3"])];
        assert_eq!(
            fit(sections, &["0", "1", "x", "2", "3", "y"]),
            [vec!["0", "1", "x", "2"], vec!["3", "y"]]
        );
    }

    #[test]
    fn slides_out_of_section_order_follow_their_new_neighbour() {
        let sections: &[(&str, &[&str])] = &[("A", &["1", "2"]), ("B", &["3", "4"])];
        assert_eq!(
            fit(sections, &["2", "3", "4", "1"]),
            [vec!["2"], vec!["3", "4", "1"]]
        );
    }

    #[test]
    fn empty_sections_stay() {
        let sections: &[(&str, &[&str])] = &[("A", &[]), ("B", &["gone"]), ("C", &["1"])];
        assert_eq!(fit(sections, &["1"]), [vec![], vec![], vec!["1"]]);
        assert_eq!(fit(&[("A", &["gone"])], &["1"]), [vec!["1"]]);
    }
}
