import type { DeckSection } from '@betteroffice/pptx';
import { createSlidePreviewPainter, type SlidePreviewPainter } from './slidePreviewPainter';
import type { PeerlessConfirmedFrame } from './peerlessViewStore';
import type { PeerlessPresentation } from './usePeerlessPresentation';

export interface PptxSlideBoardSnapshot {
  activeSlideId: string | null;
  readOnly: boolean;
  /** Empty when the deck has no sections. */
  sections: readonly DeckSection[];
  size: { width: number; height: number };
  slides: readonly { id: string; name: string | null }[];
}

/**
 * The live slide order, sections and previews, for a host that draws its own overview.
 * @experimental
 */
export interface PptxSlideBoard {
  /** Keeps its identity until something in it changes. */
  getSnapshot(): PptxSlideBoardSnapshot;
  subscribe(listener: () => void): () => void;
  /** Keeps a slide painted at a CSS width until the returned function runs. */
  paint(canvas: HTMLCanvasElement, slideId: string, width: number): () => void;
}

export function createSlideBoard(run: PeerlessPresentation): PptxSlideBoard {
  let previous: PptxSlideBoardSnapshot | undefined;
  function getSnapshot(): PptxSlideBoardSnapshot {
    const { activeSlideId, sections = [], size, slides } = run.client.state;
    const readOnly = run.store.getSnapshot().editState.readOnly;
    if (previous?.slides !== slides || previous.sections !== sections && (previous.sections.length || sections.length) ||
      previous.activeSlideId !== activeSlideId || previous.readOnly !== readOnly || previous.size !== size) {
      previous = { activeSlideId, readOnly, sections, size, slides };
    }
    return previous;
  }
  return {
    getSnapshot,
    subscribe(listener) {
      const releases = [run.store.subscribeStructure(listener), run.store.subscribePresentation(listener),
        run.store.subscribeEditState(listener)];
      return () => { for (const release of releases) release(); };
    },
    paint(canvas, slideId, width) {
      let painted: PeerlessConfirmedFrame | null | undefined;
      let painter: SlidePreviewPainter | undefined;
      let disposed = false;
      const update = () => {
        const { confirmed, thumbnails } = run.store.getSnapshot();
        const frame = confirmed?.frame.slideId === slideId ? confirmed : thumbnails.get(slideId);
        if (disposed || !frame || frame === painted) return;
        painted = frame;
        painter?.dispose();
        const dpr = canvas.ownerDocument.defaultView?.devicePixelRatio ?? 1;
        painter = createSlidePreviewPainter(canvas, frame, run,
          { scale: width / frame.displayList.width, dpr, generation: 0 },
          () => !disposed && run.current && painted === frame);
      };
      const releases = [run.store.subscribeStructure(update), run.store.subscribePresentation(update)];
      update();
      return () => {
        disposed = true;
        for (const release of releases) release();
        painter?.dispose();
      };
    },
  };
}
