import type { SlideFit } from '../fitSlideScale';
import type { PeerlessConfirmedFrame, PeerlessViewSnapshot } from './peerlessViewStore';
import { peerlessPainterFactories, type PeerlessPresentation } from './usePeerlessPresentation';

export interface SlidePreviewPainter {
  /** Paints again when the last paint was dropped. */
  resume(current: () => boolean): Promise<void>;
  dispose(): void;
}

/** Paints one still frame of a slide onto a canvas. */
export function createSlidePreviewPainter(canvas: HTMLCanvasElement, frame: PeerlessConfirmedFrame,
  run: PeerlessPresentation, fit: SlideFit, valid: () => boolean): SlidePreviewPainter {
  const painter = peerlessPainterFactories.frame(canvas, { ...fit, images: run.thumbnailImages ?? run.images,
    retainLayers: false, current: valid, fontCoverage: run.fontCoverage?.thumbnails });
  const view: PeerlessViewSnapshot = { confirmed: frame, selection: null, focused: false, caret: null,
    selectionRects: [], composition: null, echo: null, activeLine: null, activeContextBytes: 0,
    pending: [], waitingInputCount: 0, appliedThroughSeq: frame.frame.coversThroughSeq,
    presentedThroughSeq: frame.frame.coversThroughSeq,
    editState: { readOnly: true, canUndo: false, canRedo: false,
      toolbar: { target: null, storedMarks: {}, formatting: null, alignment: null,
        hyperlink: null, table: null, canEditText: false } },
    thumbnails: new Map(), dirtyThumbnailIds: new Set<string>() };
  let alive = true;
  const paint = () => {
    painter.paintFrame(frame, view);
    const completion = painter.whenPainted();
    return completion.then((painted) => {
      if (painted && alive && painter.whenPainted() === completion) painter.freeze();
    });
  };
  void paint().catch(() => {});
  return {
    async resume(current) {
      const completion = painter.whenPainted();
      if (!await completion && current() && valid() && painter.whenPainted() === completion) await paint();
    },
    dispose() { alive = false; painter.dispose(); },
  };
}
