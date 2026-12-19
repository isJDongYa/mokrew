export const uiVersion = 1;
export { default as stylesheet } from './controls.css.js';
export { slideDraftsFor, type FailedSlideText, type SlideTextAddress, type SlideTextBoxBounds } from './slide-text-drafts.js';
export { pptxPlaceholderContent } from '@mokrew/document/drawing/pptx-placeholders';
export { pptxShowOrder } from '@mokrew/document/drawing/pptx-show';
export { pptxAdvanceClock, pptxCueStart } from '@mokrew/document/drawing/pptx-timeline';
export { pictureExportNames } from '@mokrew/document/drawing/pptx-picture-export';
export { slideRibbonSettings } from './slide-ribbon-settings.js';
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

export { openPresentationOutput, presentationOutputBase64, type PresentationPrintSettings } from './pptx-publish.js';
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

export { createSlideEditorMediaControls, mountSlideMediaPlayback, observeSlideMediaBookmark, slideMediaReady, slideShowAudio, mountSlideFade } from './office-slide-media.js';
export { slideNotes, slidesRibbon, type SlideContextControls } from './office-slides.js';
export { mountPptxDrawing3d } from './pptx-drawing-3d.js';
export { openPageImages } from './pptx-page-images.js';
export { openPictureAdjustment, type AdjustmentMode } from './pptx-picture-adjustment.js';
export { type PictureExportSettings } from './pptx-picture-batch.js';
export { openPictureCarousel } from './pptx-picture-carousel.js';
export { picturePositions } from './pptx-picture-scope.js';
export { mountPptxDrawingShapeEffects, mountPptxPictureShapeEffects } from './pptx-picture-shape-effects.js';
export { mountSlideAnimationMarkers, mountSlideAnimationPane } from './slide-animation-pane.js';
export { playSlideEffect, previewSlideAnimations, slideAnimationMediaBookmark, slideAnimationTargets, slideEffectDuration, supportedSlideEffect } from './slide-animation-playback.js';
export { exportSlideBackgroundImage, placedPictureUrl, paintSlideBackground, slidePaintCss, waitForSlideBackgrounds } from './slide-background.js';
export { mountSlideAdjustmentHandles, mountSlideCanvasHover, mountSlideCanvasSelection, mountSlideCanvasTouch, mountSlideDrawingTool, mountSlideGeometry, mountSlideReadingOrder, mountSlideResizeHandles, slideGroupTarget, slideParentGroup, slideSelectionRoots, slideTargets, type SlideDrawingTool, type SlideInspector } from './slide-canvas-controls.js';
export { slideDrawingTransform } from './slide-canvas-coordinates.js';
export { mountSlideGrid, mountSlideGuides, mountSlideKeyboardNudge, mountSlideMove, mountSlideRotate } from './slide-canvas-geometry.js';
export { mountSlideChartControls } from './slide-chart-controls.js';
export { openSlideChartData } from './slide-chart-data.js';
export { openSlideChartTool, type SlideChartTool } from './slide-chart-tools.js';
export { readSlideClipboardText, slideClipboardInsertion, slidePasteModes, writeSlideClipboardText, type SlidePasteMode } from './slide-clipboard-text.js';
export { openSlidePasteOptions, readSlideClipboard, writeSlideNativeClipboard, type SlideClipboardData } from './slide-clipboard.js';
export { composeSlideComment, mountSlideCommentMarkers, mountSlideComments, slideComments, type SlideCommentTarget } from './slide-comments.js';
export { isSlideLineShape, mountSlideConnectorHandles } from './slide-connector-controls.js';
export { mountSlideFreeform } from './slide-freeform.js';
export { mountSlideInk, openSlideInkBrush, renderSlideInk, slideInkCommand, slideInkHit, type SlideInkBrush, type SlideStroke } from './slide-ink.js';
export { sameSlideTextFormatting, copySlideTextRange, editSlideInline, formatSlideTextSelection, replaceSlideText, slideAuthoredParagraphs, slideCharacterEdits, slideEditableParagraphs, slideInlineSelection, slideRunIsProtected, slideTextNeedsNativeEdit, type SlideInlineDraft, type SlideInlineEditor, type SlideTextEntry } from './slide-inline-text.js';
export { openSlideImportPicker, openSlideContentPicker, slideContentInsertions } from './slide-insert-pickers.js';
export { clearsFinal, compareSlideText, finalCommand, finalPresentation } from './slide-local-review.js';
export { presentationSystemMenu } from './slide-mac-menu.js';
export { mountSlideMasterView, slideMasterRibbon, type SlideMasterSelection } from './slide-master-view.js';
export { drawSlideMotion, mountSlideMotionPath } from './slide-motion-path.js';
export { mountSlideNavigation, mountSlideNavigationWidth, slideRosterSignature, slideTitle, type SlideNavigation, type SlideNavigationEdit, type SlidePageSelection } from './slide-navigation.js';
export { slideNotesDocument } from './slide-notes-document.js';
export { mountSlideNotesPane } from './slide-notes-pane.js';
export { mountSlideObjectList } from './slide-object-list.js';
export { applySlideParagraphStyle, applySlideRunStyle, markEditableSlideRun, updateSlideRunText } from './slide-paragraph.js';
export { mountSlidePathPoints, type SlidePathFocus } from './slide-path-point-controls.js';
export { openSlidePictureCompression } from './slide-picture-compression.js';
export { startSlidePictureCrop } from './slide-picture-crop.js';
export { renderSlidePictureEffects, slidePictureNeedsRaster } from './slide-picture-effects.js';
export { openSlideNotesPage, openSlidePrintPreview, presentationOutputPages } from './slide-print-view.js';
export { mountSlideSelectionFrame } from './slide-selection-transform.js';
export { mountSlideStrokeHitArea, slideBackgroundPattern, slideShapeGeometry } from './slide-shape-geometry.js';
export { slideTableAppearance } from './slide-table-appearance.js';
export { mountSlideTableResize, slideTableResizeCommand, slideTableResizeMinimum } from './slide-table-resize.js';
export { mountSlideTableRange, paintSlideTableRange, slideTableRange, slideTableRangeCopy } from './slide-table-selection.js';
export { mountSlideTableTool, type SlideTableTool, type TablePen } from './slide-table-tools.js';
export { mountSlideTextScene } from './slide-text-effects.js';
export { configureSlideTextBox, fitSlideTextBox, observeSlideTextLayout, slideNumberLabel } from './slide-text-layout.js';
export { waitForSlideTextPaint } from './slide-text-paint.js';
export { playSlideTransition, previewUsesPreviousSlide } from './slide-transition-player.js';
export { paintSlideTypeface, readSlideTypography, type SlideTypography } from './slide-typography.js';
export { planVideo } from './slide-video-scene.js';
export { slideWordArt } from './slide-word-art.js';
export { openSlideCompanion, openSlideSorter } from './slide-workbench-views.js';
export { offerPresentationRecovery } from './pptx-recovery.js';
