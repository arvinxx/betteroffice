// Runs inside the app that check.mjs installs.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

import * as wasm from '@betteroffice/pptx';
import * as native from '@betteroffice/pptx-native';

const entry = fileURLToPath(import.meta.resolve('@betteroffice/pptx'));
const bytes = new Uint8Array(readFileSync('demo.pptx'));

const edit = (engine) => {
  const deck = engine.openPresentation(bytes);
  try {
    const slide = deck.snapshot().slides.find(({ shapes }) => shapes.some(({ kind }) => kind === 'shape'));
    const shape = slide.shapes.find(({ kind }) => kind === 'shape');
    deck.setShapeRotation(slide.id, shape.id, 30);
    return deck.save();
  } finally {
    deck.dispose();
  }
};

await wasm.initWasm(readFileSync(join(dirname(entry), 'generated/pptx_wasm_bg.wasm')));
await native.initWasm();
const fromWasm = edit(wasm);
const fromNative = edit(native);
assert.ok(!Buffer.from(fromWasm).equals(Buffer.from(bytes)));
assert.ok(Buffer.from(fromWasm).equals(Buffer.from(fromNative)), 'both builds must save the same file');

const deck = native.openPresentation(fromNative);
const png = await deck.renderPng({ slide: 0 });
deck.dispose();
assert.equal(Buffer.from(png.slice(1, 4)).toString(), 'PNG');
assert.ok(png.length > 10_000);
assert.ok(import.meta.resolve('@betteroffice/pptx-react'));
console.log(`checked on ${process.platform}-${process.arch}: same file from both builds, ${png.length} byte picture`);
