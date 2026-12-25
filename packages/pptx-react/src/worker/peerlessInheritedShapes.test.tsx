import { deck, open } from './peerlessTestHarness';
import { afterEach, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import type { TextBoxPrimitive } from '@betteroffice/pptx';
import type { PptxAsyncEditorProps, PptxLink } from '../PptxEditor';
import { addSourceLayouts } from '../../../pptx/src/session/__fixtures__/sourceLayouts';
const { act, fireEvent } = await import('@testing-library/react');

const href = 'https://example.test/docs';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
let opened: ReturnType<typeof spyOn<typeof window, 'open'>>;
beforeEach(() => { opened = spyOn(window, 'open').mockImplementation(() => null); });
afterEach(() => { opened.mockRestore(); });

const textBox = (name: string, y: number) => `<p:sp><p:nvSpPr><p:cNvPr id="20" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>
  <a:xfrm><a:off x="100000" y="${y}"/><a:ext cx="6000000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
  <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/><a:hlinkClick r:id="link"/></a:rPr><a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`;

async function decoratedDeck() {
  const zip = await JSZip.loadAsync(await deck());
  await addSourceLayouts(zip);
  for (const [path, name, y] of [['slideLayouts/slideLayout1', 'Layout', 3000000], ['slideMasters/slideMaster1', 'Master', 4000000]] as const) {
    const xml = `ppt/${path}.xml`;
    zip.file(xml, (await zip.file(xml)!.async('string'))
      .replace('xmlns:p=', 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p=')
      .replace(/^(<p:sldLayout )/, `$1xmlns:r="${rel}" `)
      .replace('<p:spTree/>', `<p:spTree>${textBox(name, y)}</p:spTree>`));
    const rels = xml.replace(/([^/]+)$/, '_rels/$1.rels');
    zip.file(rels, (await zip.file(rels)!.async('string')).replace('</Relationships>',
      `<Relationship Id="link" Type="${rel}/hyperlink" Target="${href}" TargetMode="External"/></Relationships>`));
  }
  return zip.generateAsync({ type: 'uint8array' });
}

async function openDecorated(options: Partial<PptxAsyncEditorProps> = {}) {
  const value = await open({ file: await decoratedDeck(), ...options });
  const boxes = value.list.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
  const inherited = (prefix: string) => boxes.find((box) => box.shapeId!.startsWith(prefix))!;
  const own = boxes.find((box) => !/^(layout|master):/.test(box.shapeId!))!;
  const click = async (x: number, y: number) => {
    const point = value.point(x, y);
    await act(async () => {
      fireEvent.pointerDown(value.canvas, point);
      fireEvent.pointerUp(value.stage, point);
      fireEvent.click(value.stage, point);
      await value.api.flushPendingInput();
    });
  };
  return { ...value, inherited, own, click };
}

test.each(['layout:', 'master:'])('a click on a %s shape clears the selection instead of failing', async (prefix) => {
  const { inherited, own, click, canvas, client, point, view } = await openDecorated();
  const { x, y, w, h, lines } = inherited(prefix);
  const text = [lines[0]!.x + 20, lines[0]!.y + lines[0]!.height / 2] as const;
  for (const target of [text, [x + w / 2, y + 1] as const, [x + w / 2, y + h - 1] as const]) {
    await click(own.lines[0]!.x + 20, own.lines[0]!.y + 10);
    expect(client.state.selection?.shapeId).toBe(own.shapeId!);
    fireEvent.pointerMove(canvas, { ...point(...target), buttons: 0 });
    expect(canvas.style.cursor).toBe('default');
    await click(...target);
    expect(view.queryByText(/refused/)).toBeNull();
    expect(client.state.selection).toBeNull();
  }
});

test('links on layout and master shapes still open in a read-only deck', async () => {
  const onLinkClick = mock((_link: PptxLink) => {});
  const { inherited, click, view } = await openDecorated({ readOnly: true, onLinkClick });
  for (const prefix of ['layout:', 'master:']) {
    const line = inherited(prefix).lines[0]!;
    await click(line.x + 20, line.y + line.height / 2);
  }
  expect(onLinkClick.mock.calls.map(([link]) => link)).toEqual(Array(2).fill({ kind: 'url', href }));
  expect(view.queryByText(/refused/)).toBeNull();
});
