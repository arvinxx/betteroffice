import { expect, test } from 'bun:test';
import { moveSection, removeSection, slideRows, splitSection } from './slideSections';

const sections = [
  { id: 'a', name: 'A', slideIds: ['1', '2', '3'] },
  { id: 'b', name: 'B', slideIds: ['4'] },
  { id: 'c', name: 'C', slideIds: ['5', '6'] },
];
const shape = (value: readonly { name: string; slideIds: string[] }[]) =>
  value.map(({ name, slideIds }) => `${name}:${slideIds.join('')}`).join(' ');

test('splitting starts a section at the slide', () => {
  expect(shape(splitSection(sections, [], '2', 'New', 'First'))).toBe('A:1 New:23 B:4 C:56');
  expect(shape(splitSection(sections, [], '4', 'New', 'First'))).toBe('A:123 B:4 C:56');
  expect(shape(splitSection([], ['1', '2', '3'], '2', 'New', 'First'))).toBe('First:1 New:23');
  expect(shape(splitSection([], ['1', '2'], '1', 'New', 'First'))).toBe('New:12');
});

test('removing a section hands its slides to a neighbour', () => {
  expect(shape(removeSection(sections, 'b'))).toBe('A:1234 C:56');
  expect(shape(removeSection(sections, 'a'))).toBe('B:1234 C:56');
  expect(removeSection([sections[0]!], 'a')).toEqual([]);
});

test('a moved section takes the place of its target', () => {
  expect(shape(moveSection(sections, 'a', 'c'))).toBe('B:4 C:56 A:123');
  expect(shape(moveSection(sections, 'c', 'a'))).toBe('C:56 A:123 B:4');
});

test('collapsed sections show their first slide only', () => {
  const rows = slideRows([], sections, new Set(['a', 'b']));
  expect(rows.map(({ id, child, collapsed }) => `${id}${child ? 'c' : ''}${collapsed ? '-' : ''}`))
    .toEqual(['1-', '4', '5', '6c']);
});
