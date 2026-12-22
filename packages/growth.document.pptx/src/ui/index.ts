export const uiVersion = 1;
export { default as stylesheet } from './controls.css.js';
// A history entry belongs to an occurrence in the actual show order. Never keep
// an old surface, blob URL, player or event listener alive between occurrences.
export interface SlideMediaPosition {
  time: number;
  paused: boolean;
  rate: number;
  volume: number;
  muted: boolean;
}
export interface SlideStep {
  key: string;
  elapsed: number;
}
export interface SlideCheckpoint {
  steps: SlideStep[];
  media: Map<string, SlideMediaPosition>;
}
export const resumeSlideMedia = 'office-resume-slide-media';

export function slideShowHistory() {
  const pages = new Map<number, SlideCheckpoint>();
  const steps = new Map<string, { at: number; effects: Animation[] }>();
  let active: Animation[] | undefined;

  function run(key: string, actions: (() => void)[], elapsed = 0): void {
    // A repeated click on the same trigger supersedes its previous instance.
    remove(key);
    const effects: Animation[] = [];
    steps.set(key, { at: performance.now() - elapsed, effects });
    active = effects;
    try {
      for (const action of actions) action();
      if (elapsed) for (const animation of effects) animation.currentTime = elapsed;
    } finally { active = undefined }
  }
  function finish(key: string): void {
    const step = steps.get(key);
    if (!step) return;
    let elapsed = performance.now() - step.at;
    for (const animation of step.effects) {
      const end = animation.effect?.getComputedTiming().endTime;
      if (typeof end !== 'number' || !Number.isFinite(end) || !animation.playbackRate) continue;
      animation.finish();
      elapsed = Math.max(elapsed, end);
    }
    // A return to this slide must restore the completed click group too.
    step.at = performance.now() - elapsed;
  }
  function remove(key: string): void {
    for (const animation of steps.get(key)?.effects ?? []) animation.cancel();
    steps.delete(key);
  }
  function last(): string | undefined {
    let key: string | undefined;
    for (const id of steps.keys()) if (id !== 'entry' && !id.startsWith('bookmark:')) key = id;
    return key;
  }
  function leave(index: number, surface: HTMLElement): void {
    const now = performance.now();
    const media = new Map<string, SlideMediaPosition>();
    for (const player of surface.querySelectorAll<HTMLMediaElement>('.office-slide-media-frame audio,.office-slide-media-frame video')) {
      const id = player.closest<HTMLElement>('[data-presentation-shape]')?.dataset.presentationShape;
      if (!id || !player.readyState || !Number.isFinite(player.currentTime)) continue;
      media.set(id, { time: player.currentTime, paused: player.paused, rate: player.playbackRate,
        volume: player.volume, muted: player.muted });
    }
    pages.set(index, { steps: Array.from(steps, ([key, step]) => {
      // A blanket or a paused show can hold a group for longer than its whole
      // duration. Prefer the real animation clock over elapsed wall time.
      const clocks=step.effects.map(animation=>animation.currentTime).filter((time):time is number=>typeof time==='number');
      return { key, elapsed: clocks.length ? Math.max(...clocks) : now - step.at };
    }), media });
    for (const { effects } of steps.values()) for (const animation of effects) {
      if (animation.currentTime !== null) {
        try { animation.commitStyles() } catch { /* The outgoing target was detached. */ }
      }
      animation.cancel();
    }
    steps.clear();
  }
  return { leave, last, remove, run, finish, get: (index: number) => pages.get(index),
    track: (animations: Animation[]) => active?.push(...animations),
    dispose() {
      for (const key of steps.keys()) remove(key);
      pages.clear();
    } };
}

export { openPresentationAssembly } from './pptx-assembly.js';
export { openPptxDependencyBundle, packagePresentation } from './pptx-dependency-bundle.js';
export { confirmPresentationReplace, pptxFileActions, recentPresentations, rememberPresentation } from './pptx-file-actions.js';
export { openPresentationPackageInspection } from './presentation-package-inspection.js';
export { openSlideCapture, showSlideOcr } from './slide-capture.js';
export { mountSlideDiagramPane, slideDiagramNodes } from './slide-diagram-pane.js';
export { openSlideMediaTrim } from './slide-media-trim.js';
export { mountSlidePresenter, selectSlideAudience, type SlideAudience } from './slide-presenter.js';
export { openSlideQualityReview } from './slide-quality-review.js';
export { openSlideRecording } from './slide-recording.js';
export { mountSlideRulers } from './slide-ruler.js';
export { openSlideShapeMerge, type SlideMergeOperation, type SlideMergePreview } from './slide-shape-merge.js';
export { playSlideLaserRecording, showPens } from './slide-show-ink.js';
export { slideShowNavigation, slideShowPause } from './slide-show-navigation.js';
export { slideShowSource, type SlideShowSource } from './slide-show-source.js';
export { openSlideCountdown, showTimer } from './slide-show-timer.js';
export { slideSvgPaintTargets, type SlideSvgPaint } from './slide-svg-paint.js';
export { prepareSlideTabs, type SlideTabLayout } from './slide-tabs.js';
export { confirmSlideTextFit } from './slide-text-fit-confirm.js';
export { openSlideTimingInspection } from './slide-timing-inspection.js';
export { exportSlideVideo, type AudioCue, type VideoPage } from './slide-video.js';
export { slideVmlClipRegion } from './slide-vml-clip.js';

export { reviewBlocks } from './slide-review-text.js';
export { slideReadingText, slideSpelling } from './slide-review.js';
export const loadChineseConversion = () => import('./slide-chinese-engine.js');
export const loadQrEncoder = () => import('./slide-qr-engine.js');

export { openPresentationCompression } from './pptx-compress-presentation.js';
export { openSlideDeliveryCopy } from './pptx-delivery-copy.js';
export { pptxDrawing3dRibbon } from './pptx-drawing-3d-ribbon.js';
export { openPptxPictureBackgroundPreview } from './pptx-picture-background.js';
export { openPictureLayout } from './pptx-picture-layout.js';
export { pickSlidePixel, slidePaletteCss, type SlideColor, shapePaintShortcut, rememberSlideColor, slideColorPicker, slidePaletteColor } from './slide-color-picker.js';
export { slideDesignMenu } from './slide-design-menu.js';
export { slideDiagramGalleries } from './slide-diagram-gallery.js';
export { slideDrawingTemplate } from './slide-diagram-templates.js';
export { openDrawingActions, presentationAddress } from './slide-drawing-actions.js';
export { slideFormatCombo } from './slide-format-combo.js';
export { cropSplitButton, pictureAdjustments, pictureStyleTools } from './slide-picture-ribbon.js';
export { matchingShapeSize, shapeGridSettings } from './slide-shape-arrangement.js';
export { rememberSlideDrawingPreset, openSlideShapePicker } from './slide-shape-picker.js';
export { slideDisplayPicker, mountSlideshowChrome, slideCustomShows } from './slide-show-controls.js';
export { openTransitionSounds } from './slide-transition-sounds.js';
