use pptx_edit::{DeckSection, DeckSession, EditCtx, EditError, SectionDraft};

const DEMO: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const PRESENTATION: &str = "ppt/presentation.xml";

fn presentation_xml(bytes: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, xml) = parts
        .into_iter()
        .find(|(path, _)| path == PRESENTATION)
        .unwrap();
    String::from_utf8(xml).unwrap()
}

/// Five slides without sections.
fn plain_deck() -> Vec<u8> {
    let deck = DeckSession::open(DEMO, 1).unwrap();
    while deck.slide_ids().unwrap().len() < 5 {
        deck.insert_slide(&EditCtx::local("test"), 0, None).unwrap();
    }
    deck.save().unwrap()
}

/// `plain_deck` whose file carries an Intro section of two slides and a Body of the rest.
fn sectioned_deck() -> Vec<u8> {
    let source = plain_deck();
    let package = pptx_parse::parse_pptx(&source).unwrap();
    let list = |slides: &[pptx_parse::SlideReference]| -> String {
        slides
            .iter()
            .map(|slide| format!(r#"<p14:sldId id="{}"/>"#, slide.id))
            .collect()
    };
    let (intro, body) = package.presentation.slides.split_at(2);
    let extension = format!(
        r#"<p:ext uri="{{521415D9-36F7-43E2-AB2F-B90AF26B5E84}}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="Intro" id="{{11111111-1111-4111-8111-111111111111}}"><p14:sldIdLst>{}</p14:sldIdLst><p14:extLst><p:ext uri="kept"/></p14:extLst></p14:section><p14:section name="Body" id="{{22222222-2222-4222-8222-222222222222}}"><p14:sldIdLst>{}</p14:sldIdLst></p14:section></p14:sectionLst></p:ext>"#,
        list(intro),
        list(body)
    );
    let mut parts = ooxml_opc::unzip_parts(&source).unwrap();
    let (_, bytes) = parts
        .iter_mut()
        .find(|(path, _)| path == PRESENTATION)
        .unwrap();
    let xml = String::from_utf8(bytes.clone()).unwrap();
    assert!(!xml.contains("sectionLst"));
    let xml = if xml.contains("<p:extLst>") {
        xml.replace("<p:extLst>", &format!("<p:extLst>{extension}"))
    } else {
        xml.replace(
            "</p:presentation>",
            &format!("<p:extLst>{extension}</p:extLst></p:presentation>"),
        )
    };
    *bytes = xml.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn layout(deck: &DeckSession) -> Vec<(String, Vec<usize>)> {
    let order = deck.slide_ids().unwrap();
    deck.sections()
        .unwrap()
        .into_iter()
        .map(|section| {
            let slides = section
                .slide_ids
                .iter()
                .map(|id| order.iter().position(|live| live == id).unwrap())
                .collect();
            (section.name, slides)
        })
        .collect()
}

fn named(sections: &[(&str, &[usize])]) -> Vec<(String, Vec<usize>)> {
    sections
        .iter()
        .map(|(name, slides)| ((*name).to_owned(), slides.to_vec()))
        .collect()
}

fn assert_saved(deck: &DeckSession, expected: &[(&str, &[usize])]) -> DeckSession {
    assert_eq!(layout(deck), named(expected), "live");
    let reopened = DeckSession::open(&deck.save().unwrap(), 9).unwrap();
    assert_eq!(layout(&reopened), named(expected), "saved");
    reopened
}

fn drafts(sections: Vec<DeckSection>) -> Vec<SectionDraft> {
    sections
        .into_iter()
        .map(|section| SectionDraft {
            id: Some(section.id),
            name: section.name,
            slide_ids: section.slide_ids,
        })
        .collect()
}

#[test]
fn untouched_sections_save_byte_for_byte() {
    let source = sectioned_deck();
    let deck = DeckSession::open(&source, 1).unwrap();
    assert_eq!(
        presentation_xml(&deck.save().unwrap()),
        presentation_xml(&source)
    );
    assert_saved(&deck, &[("Intro", &[0, 1]), ("Body", &[2, 3, 4])]);
}

#[test]
fn a_moved_slide_joins_the_section_it_lands_in() {
    let source = sectioned_deck();
    let ctx = EditCtx::local("test");
    for (from, to, expected) in [
        (0, 4, [("Intro", &[0][..]), ("Body", &[1, 2, 3, 4][..])]),
        (0, 2, [("Intro", &[0]), ("Body", &[1, 2, 3, 4])]),
        (0, 1, [("Intro", &[0, 1]), ("Body", &[2, 3, 4])]),
        (4, 0, [("Intro", &[0, 1, 2]), ("Body", &[3, 4])]),
        (4, 2, [("Intro", &[0, 1]), ("Body", &[2, 3, 4])]),
    ] {
        let deck = DeckSession::open(&source, 1).unwrap();
        let slide = deck.slide_ids().unwrap()[from].clone();
        deck.move_slide(&ctx, &slide, to).unwrap();
        assert_saved(&deck, &expected);
        assert!(deck.undo());
        assert_saved(&deck, &[("Intro", &[0, 1]), ("Body", &[2, 3, 4])]);
        assert!(deck.redo());
        assert_saved(&deck, &expected);
    }
}

#[test]
fn added_and_deleted_slides_keep_every_slide_in_a_section() {
    let deck = DeckSession::open(&sectioned_deck(), 1).unwrap();
    let ctx = EditCtx::local("test");
    let ids = deck.slide_ids().unwrap();
    deck.duplicate_slide(&ctx, &ids[1], 2).unwrap();
    assert_saved(&deck, &[("Intro", &[0, 1, 2]), ("Body", &[3, 4, 5])]);
    deck.insert_slide(&ctx, 6, None).unwrap();
    deck.insert_slide(&ctx, 0, None).unwrap();
    assert_saved(&deck, &[("Intro", &[0, 1, 2, 3]), ("Body", &[4, 5, 6, 7])]);
    for id in &ids[2..] {
        deck.delete_slide(&ctx, id).unwrap();
    }
    assert_saved(&deck, &[("Intro", &[0, 1, 2, 3]), ("Body", &[4])]);
}

#[test]
fn set_sections_groups_reorders_and_undoes_in_one_step() {
    let source = plain_deck();
    let deck = DeckSession::open(&source, 1).unwrap();
    let ctx = EditCtx::local("test");
    let ids = deck.slide_ids().unwrap();
    let pick = |slides: &[usize]| slides.iter().map(|at| ids[*at].clone()).collect();
    let written = deck
        .set_sections(
            &ctx,
            &[
                SectionDraft {
                    id: None,
                    name: "Q&A <1>".into(),
                    slide_ids: pick(&[3, 0]),
                },
                SectionDraft {
                    id: None,
                    name: "Empty".into(),
                    slide_ids: Vec::new(),
                },
                SectionDraft {
                    id: None,
                    name: "Rest".into(),
                    slide_ids: pick(&[1, 2, 4]),
                },
            ],
        )
        .unwrap();
    assert_eq!(deck.slide_ids().unwrap(), pick(&[3, 0, 1, 2, 4]));
    assert_eq!(deck.sections().unwrap(), written);
    let reopened = assert_saved(
        &deck,
        &[("Q&A <1>", &[0, 1]), ("Empty", &[]), ("Rest", &[2, 3, 4])],
    );
    let saved_ids = |deck: &DeckSession| -> Vec<String> {
        deck.sections()
            .unwrap()
            .into_iter()
            .map(|section| section.id)
            .collect()
    };
    assert_eq!(saved_ids(&reopened), saved_ids(&deck));

    assert!(deck.undo());
    assert_eq!(deck.slide_ids().unwrap(), ids);
    assert!(deck.sections().unwrap().is_empty());
    assert!(!deck.can_undo());
    assert!(deck.redo());
    assert_eq!(deck.sections().unwrap(), written);
}

#[test]
fn removing_sections_keeps_the_order_and_other_extensions() {
    let source = sectioned_deck();
    let deck = DeckSession::open(&source, 1).unwrap();
    let ids = deck.slide_ids().unwrap();
    deck.set_sections(&EditCtx::local("test"), &[]).unwrap();
    assert_eq!(deck.slide_ids().unwrap(), ids);
    let xml = presentation_xml(&deck.save().unwrap());
    assert!(!xml.contains("sectionLst"));
    assert_eq!(
        xml.matches("<p:ext ").count() + 2,
        presentation_xml(&source).matches("<p:ext ").count()
    );
}

#[test]
fn renaming_keeps_unmodeled_section_markup() {
    let deck = DeckSession::open(&sectioned_deck(), 1).unwrap();
    let mut sections = drafts(deck.sections().unwrap());
    sections[0].name = "Opening".into();
    deck.set_sections(&EditCtx::local("test"), &sections)
        .unwrap();
    let xml = presentation_xml(&deck.save().unwrap());
    assert!(xml.contains(r#"name="Opening""#));
    assert!(xml.contains(r#"<p:ext uri="kept"/>"#));
}

#[test]
fn set_sections_rejects_incomplete_lists() {
    let deck = DeckSession::open(&sectioned_deck(), 1).unwrap();
    let ctx = EditCtx::local("test");
    let good = drafts(deck.sections().unwrap());
    let broken = |change: &dyn Fn(&mut Vec<SectionDraft>)| {
        let mut sections = good.clone();
        change(&mut sections);
        deck.set_sections(&ctx, &sections).unwrap_err()
    };
    let twice = good[0].slide_ids[0].clone();
    for error in [
        broken(&|sections| sections[0].slide_ids.truncate(1)),
        broken(&|sections| sections[1].slide_ids.push(twice.clone())),
        broken(&|sections| sections[1].id = sections[0].id.clone()),
        broken(&|sections| sections[1].id = Some("body".into())),
    ] {
        assert!(matches!(error, EditError::InvalidSections(_)), "{error}");
    }
    let unknown = broken(&|sections| sections[0].slide_ids[0] = "slide:none".into());
    assert!(matches!(unknown, EditError::SlideNotFound(_)));
    assert!(!deck.can_undo());
}
