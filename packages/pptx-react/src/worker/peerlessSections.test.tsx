import { open, singleSlideDeck } from './peerlessTestHarness';
import { expect, mock, test } from 'bun:test';
import { openPresentation } from '../../../pptx/src/wasm/loader';
import type { PptxAsyncEditorProps } from '../PptxEditor';
const { act, fireEvent, waitFor } = await import('@testing-library/react');

let file: Uint8Array;

/** Four slides: Intro holds two, Body holds two. */
async function sectionedDeck(): Promise<Uint8Array> {
  const source = await singleSlideDeck();
  const handle = openPresentation(source);
  try {
    const first = handle.snapshot().slides[0]!.id;
    for (let index = 1; index < 4; index++) handle.duplicateSlide(first, index);
    const ids = handle.snapshot().slides.map(({ id }) => id);
    handle.setSections([{ name: 'Intro', slideIds: ids.slice(0, 2) }, { name: 'Body', slideIds: ids.slice(2) }]);
    return handle.save();
  } finally { handle.dispose(); }
}

type Opened = Awaited<ReturnType<typeof open>>;
const names = ({ client }: Opened) => client.state.sections!.map(({ name, slideIds }) => `${name}:${
  slideIds.map((id) => client.state.slides.findIndex((slide) => slide.id === id) + 1).join('')}`).join(' ');
const numbers = ({ view }: Opened) => [...view.container.querySelectorAll('button[data-slide-id] > span:first-child')]
  .map((element) => element.textContent).join('');
const button = (value: Opened, page: number) =>
  value.view.container.querySelector<HTMLButtonElement>(`button[data-slide-id="${value.client.state.slides[page - 1]!.id}"]`)!;

async function openSections(options: Partial<PptxAsyncEditorProps> = {}) {
  file ??= await sectionedDeck();
  return open({ file, ...options });
}

async function menu(value: Opened, page: number, name: string) {
  fireEvent.contextMenu(button(value, page), { clientX: 5, clientY: 5 });
  const item = await waitFor(() => {
    const found = [...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].find((element) => element.textContent === name);
    expect(found?.getAttribute('aria-disabled')).not.toBe('true');
    return found!;
  });
  act(() => { fireEvent.click(item); });
}

function drag(from: HTMLElement, to: HTMLElement) {
  const data = new Map<string, string>();
  const dataTransfer = { getData: (type: string) => data.get(type) ?? '', setData: (type: string, value: string) => data.set(type, value) };
  act(() => { fireEvent.dragStart(from, { dataTransfer }); fireEvent.drop(to, { dataTransfer }); });
}

test('a collapsed section shows its first slide, name and size', async () => {
  const changed = mock((_ids: string[]) => {});
  const value = await openSections({ onCollapsedSectionsChange: changed });
  expect(names(value)).toBe('Intro:12 Body:34');
  expect(numbers(value)).toBe('1234');
  expect(button(value, 2).hasAttribute('data-section-child')).toBe(true);
  act(() => { fireEvent.click(value.view.getByRole('button', { name: 'Section Body', expanded: true })); });
  expect(numbers(value)).toBe('123');
  expect(value.view.getByText('Body · 2 slides')).toBeDefined();
  expect(changed).toHaveBeenLastCalledWith([value.client.state.sections![1]!.id]);
  await act(async () => { await value.api.goToSlide(4); });
  expect(button(value, 3).getAttribute('aria-current')).toBe('page');
});

test('the host can own which sections are collapsed', async () => {
  const value = await openSections({ collapsedSections: [] });
  const collapsedSections = value.client.state.sections!.map(({ id }) => id);
  act(() => { value.view.rerender(value.ui(false, false, { collapsedSections })); });
  expect(numbers(value)).toBe('13');
});

test('dropping a slide moves it into the section, and a collapsed section moves whole', async () => {
  const value = await openSections();
  drag(button(value, 1), button(value, 3));
  await waitFor(() => expect(names(value)).toBe('Intro:1 Body:234'));
  act(() => { fireEvent.click(value.view.getByRole('button', { name: 'Section Body' })); });
  drag(button(value, 2), button(value, 1));
  await waitFor(() => expect(names(value)).toBe('Body:123 Intro:4'));
});

test('the slide menu splits, renames and removes sections', async () => {
  const value = await openSections();
  await menu(value, 4, 'New section from here');
  await waitFor(() => expect(names(value)).toBe('Intro:12 Body:3 Untitled section:4'));
  await menu(value, 4, 'Rename section');
  const input = await waitFor(() => value.view.getByRole('textbox', { name: 'Rename section' }) as HTMLInputElement);
  act(() => { fireEvent.input(input, { target: { value: 'Outro' } }); fireEvent.keyDown(input, { key: 'Enter' }); });
  await waitFor(() => expect(names(value)).toBe('Intro:12 Body:3 Outro:4'));
  await menu(value, 1, 'Remove section');
  await waitFor(() => expect(names(value)).toBe('Body:123 Outro:4'));
  await act(async () => { await value.api.commands.execute('undo', null); });
  await waitFor(() => expect(names(value)).toBe('Intro:12 Body:3 Outro:4'));
});

test('read-only decks fold but do not change sections', async () => {
  const value = await openSections({ readOnly: true });
  act(() => { fireEvent.click(value.view.getByRole('button', { name: 'Section Intro' })); });
  expect(numbers(value)).toBe('134');
  expect(button(value, 3).getAttribute('draggable')).toBe('false');
  await expect((await value.api.handleAsync()).setSections([])).rejects.toThrow();
});

test('the slide board follows sections and paints previews', async () => {
  const value = await openSections();
  const board = value.api.slideBoard!;
  const before = board.getSnapshot();
  expect(board.getSnapshot()).toBe(before);
  expect(before.sections.map(({ name }) => name)).toEqual(['Intro', 'Body']);
  const listener = mock(() => {});
  const release = board.subscribe(listener);
  const canvas = document.createElement('canvas');
  const stop = board.paint(canvas, before.slides[0]!.id, 200);
  await waitFor(() => expect(canvas.style.width).toBe('200px'));
  await act(async () => { await (await value.api.handleAsync()).setSections([]); });
  expect(listener).toHaveBeenCalled();
  expect(board.getSnapshot().sections).toEqual([]);
  expect(value.view.container.querySelector('[data-slide-section]')).toBeNull();
  stop();
  release();
});
