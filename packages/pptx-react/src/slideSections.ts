import type { DeckSection, DeckSectionDraft } from '@betteroffice/pptx';

type Sections = readonly DeckSectionDraft[];

/** Starts a section at a slide. Slides before it keep their section, or get `defaultName`. */
export function splitSection(sections: Sections, slideIds: readonly string[], slideId: string,
  name: string, defaultName: string): DeckSectionDraft[] {
  const current: Sections = sections.length ? sections : [{ name: defaultName, slideIds: [...slideIds] }];
  return current.flatMap((section) => {
    const at = section.slideIds.indexOf(slideId);
    if (at < 0) return [section];
    const next = { name, slideIds: section.slideIds.slice(at) };
    if (at > 0) return [{ ...section, slideIds: section.slideIds.slice(0, at) }, next];
    return sections.length ? [section] : [next];
  });
}

/** Drops a section; its slides join the one before it. */
export function removeSection(sections: Sections, id: string): DeckSectionDraft[] {
  const at = sections.findIndex((section) => section.id === id);
  if (at < 0 || sections.length === 1) return [];
  const into = at > 0 ? at - 1 : 1;
  const slideIds = at > 0 ? [...sections[into]!.slideIds, ...sections[at]!.slideIds]
    : [...sections[at]!.slideIds, ...sections[into]!.slideIds];
  return sections.flatMap((section, index) => index === at ? []
    : index === into ? [{ ...section, slideIds }] : [section]);
}

export function renameSection(sections: Sections, id: string, name: string): DeckSectionDraft[] {
  return sections.map((section) => section.id === id ? { ...section, name } : section);
}

/** Moves a whole section to another one's place. */
export function moveSection(sections: Sections, id: string, targetId: string): DeckSectionDraft[] {
  const from = sections.findIndex((section) => section.id === id);
  const to = sections.findIndex((section) => section.id === targetId);
  const next = [...sections];
  if (from < 0 || to < 0 || from === to) return next;
  next.splice(to, 0, ...next.splice(from, 1));
  return next;
}

/** One row of the slide panel. */
export interface SlideRow {
  id: string;
  /** Set on a section's first slide. */
  cover?: DeckSection;
  collapsed: boolean;
  child: boolean;
}

/** The slides a panel shows: collapsed sections keep only their first slide. */
export function slideRows(slideIds: readonly string[], sections: readonly DeckSection[],
  collapsed: ReadonlySet<string>): SlideRow[] {
  if (!sections.length) return slideIds.map((id) => ({ id, collapsed: false, child: false }));
  return sections.flatMap((section) => {
    const closed = collapsed.has(section.id) && section.slideIds.length > 1;
    return (closed ? section.slideIds.slice(0, 1) : section.slideIds).map((id, index) => ({
      id, collapsed: closed, child: index > 0, ...(index === 0 ? { cover: section } : {}),
    }));
  });
}
