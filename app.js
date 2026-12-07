import {
  WORD_STYLES,
  resolveCanonicalStyleKey,
  parseNumberedHeadingPrefix,
  svgMarkupToPngBytes,
  parseDocxToMarkdown,
  buildDocxFromMarkdown,
} from './docx-bridge.js';

const STYLE_LABELS = Object.fromEntries(WORD_STYLES.map((s) => [s.key, s.wordName]));

function cloneDefaultStylesRegistry() {
  return WORD_STYLES.map((s) => ({ ...s, isBuiltIn: true }));
}

const state = {
  docName: 'documento_tecnico',
  mediaStore: {}, // 'media/foo.png' -> { bytes, ext, dataUrl }
  preservedDrawings: {}, // 'shape-1' -> { xml, svg }
  mediaCounter: 1,
  theme: localStorage.getItem('docxmd_theme') || 'light',
  zoom: Number(localStorage.getItem('docxmd_zoom')) || 100,
  docFont: 'Calibri',
  docFontSizePt: 11,
  pageLayout: {
    size: 'A4',
    orientation: 'portrait',
    margins: 'normal',
    customMargins: null,
    columns: 1,
    header: '',
    footer: '',
    firstPageDifferent: false,
    evenOddDifferent: false,
    headerFirst: '',
    footerFirst: '',
    headerEven: '',
    footerEven: '',
  },
  sectionLayouts: {}, // sectionIdx -> { size, orientation, margins, customMargins, columns } (Word view only, never saved in MD)
  activeSectionIdx: 0,
  cachedNormalizedMd: null,
  cachedLines: null,
  lastActiveStyleCounts: {},
  lastOutlineHeadings: [],
  historyDiffSnapIdx: -1,
  lastCanonicalClipboard: '',
  editingChrome: null,
  copiedFormat: null,
  formatPainterSticky: false,
  clearFormattingSticky: false,
  chartType: 'column',
  lastTableClipboard: '',
  lastEditorSide: 'word', // 'word' | 'markdown'
  savedWordRange: null,
  savedMdSelection: { start: 0, end: 0 },
  activeEqRange: null, // { start, end } in normalized markdownEditor.value
  activeEqDisplay: false,
  isSyncingEq: false,
  mathFieldEl: null,
  mathLiveStatus: 'idle', // 'idle' | 'loading' | 'ready' | 'fallback'
  activeWordLineRange: null, // { lineStart, lineEnd, kind }
  wordDirtyNeedsReindex: false,
  draggedWordBlock: null, // { start, end }
  lastRenderedBlockCount: 0,
  tableSelection: null, // { tableWrap, mode, rows: Set, cols: Set, anchor }
  tableDragAnchor: null,
  stylesRegistry: cloneDefaultStylesRegistry(),
  stylesFilter: 'active', // 'active' | 'all'
  sideTab: 'styles', // 'styles' | 'outline' | 'comments' | 'history'
  collapsedHeadings: new Set(),
  editingStyleKey: null,
  history: [], // [{ md, selStart, selEnd, typing }]
  historyIndex: -1,
  lastTypingAt: 0,
  isRestoringHistory: false,
  lastConvertedDownload: null, // { ext: 'md' | 'docx', filename }
  tabs: [],
  activeTabId: null,
  tabCounter: 1,
  scrollSyncSource: null,
  lineCount: 1,
  lineOffsets: [0],
  renderDebounceTimer: null,
  idleWorkHandle: null,
  deferredMathObserver: null,
  docSnapshots: {}, // tabId -> [{ ts, label, md }]
  activeComments: [], // [{ index, line, author, date, text }]
  slashState: null, // { targetType: 'markdown' | 'word', startPos, node, endOffset, activeIdx, items }
  cmdPaletteMatches: [],
  cmdPaletteActiveIdx: 0,
  svgStudio: {
    tool: 'rect',
    items: [],
    selectedIds: [],
    nextId: 1,
    history: [],
    historyIdx: -1,
    preserveLoadedOnce: false,
    editingRange: null,
  },
};

const el = {
  fileInput: document.getElementById('fileInput'),
  imageInsertInput: document.getElementById('imageInsertInput'),
  btnUndo: document.getElementById('btnUndo'),
  btnRedo: document.getElementById('btnRedo'),
  btnHeaderExportMenu: document.getElementById('btnHeaderExportMenu'),
  headerExportMenu: document.getElementById('headerExportMenu'),
  btnRibbonExportMenu: document.getElementById('btnRibbonExportMenu'),
  ribbonExportMenu: document.getElementById('ribbonExportMenu'),
  btnExportDocx: document.getElementById('btnExportDocx'),
  btnExportHtml: document.getElementById('btnExportHtml'),
  btnDownloadConverted: document.getElementById('btnDownloadConverted'),
  btnExportMdStandalone: document.getElementById('btnExportMdStandalone'),
  btnExportMdCanonical: document.getElementById('btnExportMdCanonical'),
  btnCopyMdCanonical: document.getElementById('btnCopyMdCanonical'),
  btnExportZip: document.getElementById('btnExportZip'),
  btnPrint: document.getElementById('btnPrint'),
  btnCmdPalette: document.getElementById('btnCmdPalette'),
  btnThemeToggle: document.getElementById('btnThemeToggle'),
  docTabsBar: document.getElementById('docTabsBar'),
  btnTabsScrollLeft: document.getElementById('btnTabsScrollLeft'),
  btnTabsScrollRight: document.getElementById('btnTabsScrollRight'),
  btnNewDocTab: document.getElementById('btnNewDocTab'),
  btnZoomOut: document.getElementById('btnZoomOut'),
  zoomSlider: document.getElementById('zoomSlider'),
  btnZoomIn: document.getElementById('btnZoomIn'),
  btnZoomReset: document.getElementById('btnZoomReset'),
  zoomLabel: document.getElementById('zoomLabel'),
  fontFamilySelect: document.getElementById('fontFamilySelect'),
  fontSizeSelect: document.getElementById('fontSizeSelect'),
  btnFontGrow: document.getElementById('btnFontGrow'),
  btnFontShrink: document.getElementById('btnFontShrink'),
  btnClipboardPaste: document.getElementById('btnClipboardPaste'),
  btnClipboardCut: document.getElementById('btnClipboardCut'),
  btnClipboardCopy: document.getElementById('btnClipboardCopy'),
  btnFormatPainter: document.getElementById('btnFormatPainter'),
  btnInsertChart: document.getElementById('btnInsertChart'),
  btnHeaderFooterMenu: document.getElementById('btnHeaderFooterMenu'),
  headerFooterMenu: document.getElementById('headerFooterMenu'),
  chartModal: document.getElementById('chartModal'),
  btnCloseChartModal: document.getElementById('btnCloseChartModal'),
  btnCancelChartModal: document.getElementById('btnCancelChartModal'),
  btnInsertChartConfirm: document.getElementById('btnInsertChartConfirm'),
  chartTypeBtns: document.querySelectorAll('[data-chart-type]'),
  chartTitleInput: document.getElementById('chartTitleInput'),
  chartPaletteSelect: document.getElementById('chartPaletteSelect'),
  chartDocTableSelect: document.getElementById('chartDocTableSelect'),
  btnChartImportDocTable: document.getElementById('btnChartImportDocTable'),
  chartCsvFileInput: document.getElementById('chartCsvFileInput'),
  btnChartLoadSample: document.getElementById('btnChartLoadSample'),
  chartDataInput: document.getElementById('chartDataInput'),
  chartDataHint: document.getElementById('chartDataHint'),
  chartLivePreview: document.getElementById('chartLivePreview'),
  btnClearFormatting: document.getElementById('btnClearFormatting'),
  btnParaChecklist: document.getElementById('btnParaChecklist'),
  btnParaOutdent: document.getElementById('btnParaOutdent'),
  btnParaIndent: document.getElementById('btnParaIndent'),
  btnTextColorDropdown: document.getElementById('btnTextColorDropdown'),
  textColorDropdownMenu: document.getElementById('textColorDropdownMenu'),
  textColorBarPreview: document.getElementById('textColorBarPreview'),
  customTextColorInput: document.getElementById('customTextColorInput'),
  alignBtns: document.querySelectorAll('[data-align]'),
  btnAlignDropdown: document.getElementById('btnAlignDropdown'),
  alignDropdownMenu: document.getElementById('alignDropdownMenu'),
  alignDropdownIcon: document.getElementById('alignDropdownIcon'),
  ribbonShell: document.getElementById('ribbonShell'),
  ribbonBody: document.getElementById('ribbonBody'),
  btnToggleRibbonCollapse: document.getElementById('btnToggleRibbonCollapse'),
  ribbonPanels: document.querySelectorAll('[data-ribbon-panel]'),
  stylesGallery: document.getElementById('stylesGallery'),
  btnStylesPrev: document.getElementById('btnStylesPrev'),
  btnStylesNext: document.getElementById('btnStylesNext'),
  btnToggleOutlinePane: document.getElementById('btnToggleOutlinePane'),
  btnOpenStylesFromRibbon: document.getElementById('btnOpenStylesFromRibbon'),
  stylesSidePane: document.getElementById('stylesSidePane'),
  sideTabBtns: document.querySelectorAll('[data-side-tab]'),
  sidePanelStylesBody: document.getElementById('sidePanelStylesBody'),
  sidePanelOutlineBody: document.getElementById('sidePanelOutlineBody'),
  sidePanelCommentsBody: document.getElementById('sidePanelCommentsBody'),
  sidePanelHistoryBody: document.getElementById('sidePanelHistoryBody'),
  stylesActiveCount: document.getElementById('stylesActiveCount'),
  stylesPaneList: document.getElementById('stylesPaneList'),
  outlineHeadingCount: document.getElementById('outlineHeadingCount'),
  btnExpandAllSections: document.getElementById('btnExpandAllSections'),
  outlinePaneList: document.getElementById('outlinePaneList'),
  btnToggleCommentsPane: document.getElementById('btnToggleCommentsPane'),
  commentsCount: document.getElementById('commentsCount'),
  commentsPaneCount: document.getElementById('commentsPaneCount'),
  btnAddCommentQuick: document.getElementById('btnAddCommentQuick'),
  commentsPaneList: document.getElementById('commentsPaneList'),
  historyPaneCount: document.getElementById('historyPaneCount'),
  btnSaveSnapshotNow: document.getElementById('btnSaveSnapshotNow'),
  historyDiffView: document.getElementById('historyDiffView'),
  historyPaneList: document.getElementById('historyPaneList'),
  btnHfFirstPageDiff: document.getElementById('btnHfFirstPageDiff'),
  btnHfEditHeaderFirst: document.getElementById('btnHfEditHeaderFirst'),
  btnHfEditFooterFirst: document.getElementById('btnHfEditFooterFirst'),
  btnHfEvenOddDiff: document.getElementById('btnHfEvenOddDiff'),
  btnMoreBlocksMenu: document.getElementById('btnMoreBlocksMenu'),
  moreBlocksMenu: document.getElementById('moreBlocksMenu'),
  btnNewStyle: document.getElementById('btnNewStyle'),
  btnCloseStylesPane: document.getElementById('btnCloseStylesPane'),
  stylesFilterBtns: document.querySelectorAll('[data-styles-filter]'),
  customWordStylesCss: document.getElementById('customWordStylesCss'),
  dynamicPrintPageCss: document.getElementById('dynamicPrintPageCss'),
  styleModal: document.getElementById('styleModal'),
  styleModalTitle: document.getElementById('styleModalTitle'),
  btnCloseStyleModal: document.getElementById('btnCloseStyleModal'),
  btnCancelStyleModal: document.getElementById('btnCancelStyleModal'),
  btnSaveStyleModal: document.getElementById('btnSaveStyleModal'),
  styleEditName: document.getElementById('styleEditName'),
  styleEditBasedOn: document.getElementById('styleEditBasedOn'),
  styleEditColor: document.getElementById('styleEditColor'),
  styleEditSize: document.getElementById('styleEditSize'),
  styleEditBold: document.getElementById('styleEditBold'),
  styleEditItalic: document.getElementById('styleEditItalic'),
  styleEditKeyInfo: document.getElementById('styleEditKeyInfo'),

  btnInsertTable: document.getElementById('btnInsertTable'),
  btnOpenShapeModal: document.getElementById('btnOpenShapeModal'),
  btnToggleFind: document.getElementById('btnToggleFind'),

  btnOpenEqFromRibbon: document.getElementById('btnOpenEqFromRibbon'),
  eqEditorPanel: document.getElementById('eqEditorPanel'),
  eqLinkBadge: document.getElementById('eqLinkBadge'),
  btnEqNewAtCursor: document.getElementById('btnEqNewAtCursor'),
  btnEqKeyboard: document.getElementById('btnEqKeyboard'),
  btnEqClear: document.getElementById('btnEqClear'),
  btnEqToggleModeTag: document.getElementById('btnEqToggleModeTag'),
  btnCloseEqPanel: document.getElementById('btnCloseEqPanel'),
  eqSymbolsGrid: document.getElementById('eqSymbolsGrid'),
  eqSymCatBtns: document.querySelectorAll('[data-eq-symcat]'),
  eqStructBtns: document.querySelectorAll('[data-eq-struct]'),
  eqStructPopover: document.getElementById('eqStructPopover'),
  eqStructPopTitle: document.getElementById('eqStructPopTitle'),
  eqStructPopGrid: document.getElementById('eqStructPopGrid'),
  btnCloseStructPop: document.getElementById('btnCloseStructPop'),
  eqVisualHost: document.getElementById('eqVisualHost'),
  eqKatexFallback: document.getElementById('eqKatexFallback'),
  mathliveStatus: document.getElementById('mathliveStatus'),
  eqLatexInput: document.getElementById('eqLatexInput'),
  eqModeBtns: document.querySelectorAll('[data-eq-mode]'),

  findBar: document.getElementById('findBar'),
  findInput: document.getElementById('findInput'),
  replaceInput: document.getElementById('replaceInput'),
  btnFindNext: document.getElementById('btnFindNext'),
  btnReplaceOne: document.getElementById('btnReplaceOne'),
  btnReplaceAll: document.getElementById('btnReplaceAll'),
  findCount: document.getElementById('findCount'),
  btnCloseFind: document.getElementById('btnCloseFind'),

  workspace: document.getElementById('workspace'),
  paneEditor: document.getElementById('paneEditor'),
  panePreview: document.getElementById('panePreview'),
  mainSplitter: document.getElementById('mainSplitter'),
  docNameBadge: document.getElementById('docNameBadge'),
  viewTabs: document.querySelectorAll('.tab-btn'),
  btnToggleAssets: document.getElementById('btnToggleAssets'),
  assetsCount: document.getElementById('assetsCount'),
  assetsDrawer: document.getElementById('assetsDrawer'),
  btnConvertImgsToBase64: document.getElementById('btnConvertImgsToBase64'),
  btnConvertBase64ToFiles: document.getElementById('btnConvertBase64ToFiles'),
  btnCloseAssets: document.getElementById('btnCloseAssets'),
  assetsGrid: document.getElementById('assetsGrid'),

  markdownEditor: document.getElementById('markdownEditor'),
  editorStats: document.getElementById('editorStats'),
  chkShowStyleBadges: document.getElementById('chkShowStyleBadges'),
  chkSyncScroll: document.getElementById('chkSyncScroll'),
  wordRulerTopWrap: document.getElementById('wordRulerTopWrap'),
  wordRulerTop: document.getElementById('wordRulerTop'),
  wordRulerLeft: document.getElementById('wordRulerLeft'),
  previewScrollArea: document.getElementById('previewScrollArea'),
  btnPageMargins: document.getElementById('btnPageMargins'),
  marginsMenu: document.getElementById('marginsMenu'),
  btnPageOrientation: document.getElementById('btnPageOrientation'),
  orientationMenu: document.getElementById('orientationMenu'),
  btnPageSize: document.getElementById('btnPageSize'),
  sizeMenu: document.getElementById('sizeMenu'),
  btnPageColumns: document.getElementById('btnPageColumns'),
  columnsMenu: document.getElementById('columnsMenu'),
  wordPreview: document.getElementById('wordPreview'),
  wtSelectionFloat: document.getElementById('wtSelectionFloat'),

  slashMenu: document.getElementById('slashMenu'),
  ctxMenu: document.getElementById('ctxMenu'),
  cmdPaletteModal: document.getElementById('cmdPaletteModal'),
  cmdPaletteInput: document.getElementById('cmdPaletteInput'),
  btnCloseCmdPalette: document.getElementById('btnCloseCmdPalette'),
  cmdPaletteList: document.getElementById('cmdPaletteList'),

  shapeModal: document.getElementById('shapeModal'),
  btnCloseShapeModal: document.getElementById('btnCloseShapeModal'),
  btnCancelShape: document.getElementById('btnCancelShape'),
  btnInsertShapeConfirm: document.getElementById('btnInsertShapeConfirm'),
  svgToolBtns: document.querySelectorAll('[data-svg-tool]'),
  btnSvgBringFront: document.getElementById('btnSvgBringFront'),
  btnSvgStepForward: document.getElementById('btnSvgStepForward'),
  btnSvgStepBackward: document.getElementById('btnSvgStepBackward'),
  btnSvgSendBack: document.getElementById('btnSvgSendBack'),
  btnSvgAlignLeft: document.getElementById('btnSvgAlignLeft'),
  btnSvgAlignCenter: document.getElementById('btnSvgAlignCenter'),
  btnSvgDuplicate: document.getElementById('btnSvgDuplicate'),
  btnSvgPresetFlow: document.getElementById('btnSvgPresetFlow'),
  btnSvgUndo: document.getElementById('btnSvgUndo'),
  btnSvgRedo: document.getElementById('btnSvgRedo'),
  btnSvgDeleteSel: document.getElementById('btnSvgDeleteSel'),
  btnSvgClear: document.getElementById('btnSvgClear'),
  shapeText: document.getElementById('shapeText'),
  shapeTextColor: document.getElementById('shapeTextColor'),
  shapeFontSize: document.getElementById('shapeFontSize'),
  shapeFill: document.getElementById('shapeFill'),
  shapeNoFill: document.getElementById('shapeNoFill'),
  shapeStroke: document.getElementById('shapeStroke'),
  shapeNoStroke: document.getElementById('shapeNoStroke'),
  shapeStrokeWidth: document.getElementById('shapeStrokeWidth'),
  shapeStrokeDash: document.getElementById('shapeStrokeDash'),
  shapeRadius: document.getElementById('shapeRadius'),
  shapeRadiusVal: document.getElementById('shapeRadiusVal'),
  shapeWidth: document.getElementById('shapeWidth'),
  shapeHeight: document.getElementById('shapeHeight'),
  shapeAutoFit: document.getElementById('shapeAutoFit'),
  shapeSnapGrid: document.getElementById('shapeSnapGrid'),
  svgSelectionInfo: document.getElementById('svgSelectionInfo'),
  shapeLivePreview: document.getElementById('shapeLivePreview'),
  svgDrawCanvas: document.getElementById('svgDrawCanvas'),
  svgRawInput: document.getElementById('svgRawInput'),

  toastContainer: document.getElementById('toastContainer'),
};

/* ==========================================================================
   Helpers & Theme
   ========================================================================== */

function showToast(msg, type = 'info', ms = 3600) {
  const node = document.createElement('div');
  node.className = `toast ${type}`;
  node.textContent = msg;
  el.toastContainer.appendChild(node);
  setTimeout(() => node.remove(), ms);
}

function applyTheme(theme) {
  const valid = ['light', 'sepia', 'dark'].includes(theme) ? theme : 'light';
  state.theme = valid;
  document.documentElement.setAttribute('data-theme', valid);
  if (el.btnThemeToggle) {
    el.btnThemeToggle.textContent = valid === 'dark' ? '🌙' : valid === 'sepia' ? '📜' : '☀';
    el.btnThemeToggle.title = `Tema actual: ${valid === 'dark' ? 'Oscuro' : valid === 'sepia' ? 'Sepia' : 'Claro'} (clic para cambiar)`;
  }
}

function applyWordZoom(pct) {
  const clamped = Math.max(60, Math.min(160, Math.round(Number(pct) || 100)));
  state.zoom = clamped;
  localStorage.setItem('docxmd_zoom', String(clamped));
  if (el.wordPreview) el.wordPreview.style.zoom = `${clamped}%`;
  if (el.wordRulerLeft) el.wordRulerLeft.style.zoom = `${clamped}%`;
  if (el.zoomSlider) el.zoomSlider.value = String(clamped);
  if (el.zoomLabel) el.zoomLabel.textContent = `${clamped}%`;
  requestAnimationFrame(renderWordRulers);
}

const PAGE_CM_PRESETS = {
  A4: { w: 21.0, h: 29.7, label: 'A4' },
  Letter: { w: 21.59, h: 27.94, label: 'Carta' },
  A3: { w: 29.7, h: 42.0, label: 'A3' },
};

const MARGIN_CM_PRESETS = {
  normal: { top: 2.54, right: 2.54, bottom: 2.54, left: 2.54, label: 'Normal' },
  narrow: { top: 1.27, right: 1.27, bottom: 1.27, left: 1.27, label: 'Estrecho' },
  moderate: { top: 2.54, right: 1.91, bottom: 2.54, left: 1.91, label: 'Moderado' },
  wide: { top: 2.54, right: 5.08, bottom: 2.54, left: 5.08, label: 'Ancho' },
};

function getEffectivePageMetrics(layoutOverride = null) {
  const lay = layoutOverride || state.pageLayout || {};
  const sizeKey = PAGE_CM_PRESETS[lay.size] ? lay.size : 'A4';
  const base = PAGE_CM_PRESETS[sizeKey];
  const isLand = lay.orientation === 'landscape';
  const wCm = isLand ? base.h : base.w;
  const hCm = isLand ? base.w : base.h;
  const isCustom = lay.margins === 'custom' && lay.customMargins && typeof lay.customMargins === 'object';
  const marKey = isCustom ? 'custom' : MARGIN_CM_PRESETS[lay.margins] ? lay.margins : 'normal';
  const mar = isCustom
    ? {
        top: Math.max(0.5, Number(lay.customMargins.top) || 2.54),
        right: Math.max(0.5, Number(lay.customMargins.right) || 2.54),
        bottom: Math.max(0.5, Number(lay.customMargins.bottom) || 2.54),
        left: Math.max(0.5, Number(lay.customMargins.left) || 2.54),
        label: `Pers. (${(Number(lay.customMargins.left) || 2.54).toFixed(1)}/${(Number(lay.customMargins.right) || 2.54).toFixed(1)} cm)`,
      }
    : MARGIN_CM_PRESETS[marKey];
  const cols = [1, 2, 3].includes(Number(lay.columns)) ? Number(lay.columns) : 1;
  const pxPerCm = 37.8;
  return {
    sizeKey,
    sizeLabel: base.label,
    orientation: isLand ? 'landscape' : 'portrait',
    marKey,
    marLabel: mar.label,
    cols,
    wCm,
    hCm,
    mar,
    pxPerCm,
    wPx: Math.round(wCm * pxPerCm),
    hPx: Math.round(hCm * pxPerCm),
    padTopPx: Math.round(mar.top * pxPerCm),
    padRightPx: Math.round(mar.right * pxPerCm),
    padBottomPx: Math.round(mar.bottom * pxPerCm),
    padLeftPx: Math.round(mar.left * pxPerCm),
  };
}

function renderWordRulers() {
  if (!el.wordPreview || !el.wordRulerTop || !el.wordRulerTopWrap) return;
  const m = getEffectivePageMetrics();
  const pageRect = el.wordPreview.getBoundingClientRect();
  const wrapRect = el.wordRulerTopWrap.getBoundingClientRect();
  if (pageRect.width < 40) return;

  const zoomFactor = pageRect.width / m.wPx;
  const leftOffsetPx = Math.round(pageRect.left - wrapRect.left);
  el.wordRulerTop.style.width = `${Math.round(pageRect.width)}px`;
  el.wordRulerTop.style.left = `${leftOffsetPx}px`;
  el.wordRulerTop.style.marginLeft = '0';

  const ml = m.padLeftPx * zoomFactor;
  const mr = m.padRightPx * zoomFactor;
  const pxCm = pageRect.width / m.wCm;
  const topHtml = [
    `<div class="ruler-margin-shade" style="left:0;top:0;bottom:0;width:${ml.toFixed(1)}px;"></div>`,
    `<div class="ruler-margin-shade" style="right:0;top:0;bottom:0;width:${mr.toFixed(1)}px;"></div>`,
  ];

  if (m.cols > 1) {
    const contentW = Math.max(20, pageRect.width - ml - mr);
    const gapPx = (m.cols === 3 ? 24 : 32) * zoomFactor;
    const colW = (contentW - gapPx * (m.cols - 1)) / m.cols;
    for (let c = 1; c < m.cols; c++) {
      const gx = ml + c * colW + (c - 1) * gapPx;
      topHtml.push(`<div class="ruler-col-gap" style="left:${gx.toFixed(1)}px;width:${gapPx.toFixed(1)}px;"></div>`);
    }
  }

  for (let cm = 0; cm <= Math.floor(m.wCm * 2) / 2; cm += 0.5) {
    const x = cm * pxCm;
    const isWhole = Math.abs(cm - Math.round(cm)) < 0.01;
    const tickH = isWhole ? 8 : 4;
    topHtml.push(`<div class="ruler-tick" style="left:${x.toFixed(1)}px;bottom:0;width:1px;height:${tickH}px;"></div>`);
    if (isWhole && cm > 0 && cm < m.wCm - 0.3) {
      const relCm = Math.round(cm - m.mar.left);
      if (relCm >= 0 && cm <= m.wCm - m.mar.right + 0.2) {
        topHtml.push(`<span class="ruler-tick-num" style="left:${(x + 2).toFixed(1)}px;top:2px;">${relCm}</span>`);
      }
    }
  }
  topHtml.push(
    `<div class="ruler-drag-handle ruler-handle-x" data-ruler-margin="left" title="Arrastrar margen izquierdo (${m.mar.left.toFixed(2)} cm)" style="left:${ml.toFixed(1)}px;"></div>`,
    `<div class="ruler-drag-handle ruler-handle-x" data-ruler-margin="right" title="Arrastrar margen derecho (${m.mar.right.toFixed(2)} cm)" style="left:${(pageRect.width - mr).toFixed(1)}px;"></div>`
  );
  el.wordRulerTop.innerHTML = topHtml.join('');

  if (el.wordRulerLeft) {
    const unzoomedH = Math.max(m.hPx, el.wordPreview.offsetHeight || m.hPx);
    el.wordRulerLeft.style.height = `${Math.round(unzoomedH)}px`;
    const mt = m.padTopPx;
    const mb = m.padBottomPx;
    const vPxCm = m.pxPerCm;
    const leftHtml = [
      `<div class="ruler-margin-shade" style="left:0;right:0;top:0;height:${mt}px;"></div>`,
      `<div class="ruler-margin-shade" style="left:0;right:0;bottom:0;height:${mb}px;"></div>`,
    ];
    const maxVcm = Math.floor(unzoomedH / vPxCm);
    for (let cm = 0; cm <= maxVcm; cm += 0.5) {
      const y = cm * vPxCm;
      const isWhole = Math.abs(cm - Math.round(cm)) < 0.01;
      const tickW = isWhole ? 8 : 4;
      leftHtml.push(`<div class="ruler-tick" style="top:${y.toFixed(1)}px;right:0;height:1px;width:${tickW}px;"></div>`);
      if (isWhole && cm > 0 && cm < maxVcm) {
        leftHtml.push(`<span class="ruler-tick-num" style="top:${(y + 1).toFixed(1)}px;left:2px;">${cm}</span>`);
      }
    }
    leftHtml.push(
      `<div class="ruler-drag-handle ruler-handle-y" data-ruler-margin="top" title="Arrastrar margen superior (${m.mar.top.toFixed(2)} cm)" style="top:${mt}px;"></div>`,
      `<div class="ruler-drag-handle ruler-handle-y" data-ruler-margin="bottom" title="Arrastrar margen inferior (${m.mar.bottom.toFixed(2)} cm)" style="top:${Math.max(mt + 20, unzoomedH - mb)}px;"></div>`
    );
    el.wordRulerLeft.innerHTML = leftHtml.join('');
  }
}

function initRulerMarginDrag() {
  const LABELS = { left: 'Izq', right: 'Der', top: 'Sup', bottom: 'Inf' };
  const onDown = (e) => {
    const handle = e.target.closest?.('.ruler-drag-handle[data-ruler-margin]');
    if (!handle || !el.wordPreview) return;
    e.preventDefault();
    const side = handle.dataset.rulerMargin;
    const isX = side === 'left' || side === 'right';
    const m = getEffectivePageMetrics();
    const pageRect = el.wordPreview.getBoundingClientRect();
    const zoomFactor = pageRect.width / m.wPx || 1;
    const pxCmX = pageRect.width / m.wCm;
    const pxCmY = (m.pxPerCm * (state.zoom || 100)) / 100;
    const startX = e.clientX;
    const startY = e.clientY;
    const baseMar = { top: m.mar.top, right: m.mar.right, bottom: m.mar.bottom, left: m.mar.left };

    handle.classList.add('dragging');
    const guide = document.createElement('div');
    guide.className = `ruler-drag-guide ${isX ? 'x' : 'y'}`;
    const tip = document.createElement('div');
    tip.className = 'ruler-drag-tooltip';
    document.body.appendChild(guide);
    document.body.appendChild(tip);

    const updateGuideAndTip = (ev, cmVal) => {
      const curPage = el.wordPreview.getBoundingClientRect();
      if (isX) {
        const lineX = side === 'left'
          ? curPage.left + cmVal * m.pxPerCm * zoomFactor
          : curPage.right - cmVal * m.pxPerCm * zoomFactor;
        guide.style.left = `${Math.round(lineX)}px`;
        guide.style.top = `${Math.round(curPage.top - 22)}px`;
        guide.style.height = `${Math.round(Math.min(window.innerHeight - curPage.top + 10, curPage.height + 24))}px`;
        tip.style.left = `${Math.round(lineX + 8)}px`;
        tip.style.top = `${Math.round(Math.max(8, curPage.top - 20))}px`;
      } else {
        const z = (state.zoom || 100) / 100;
        const lineY = side === 'top'
          ? curPage.top + cmVal * m.pxPerCm * z
          : curPage.bottom - cmVal * m.pxPerCm * z;
        guide.style.top = `${Math.round(lineY)}px`;
        guide.style.left = `${Math.round(curPage.left - 22)}px`;
        guide.style.width = `${Math.round(curPage.width + 26)}px`;
        tip.style.left = `${Math.round(curPage.left + 12)}px`;
        tip.style.top = `${Math.round(Math.max(8, lineY - 24))}px`;
      }
      tip.textContent = `${LABELS[side]}: ${cmVal.toFixed(2)} cm`;
    };

    updateGuideAndTip(e, baseMar[side]);

    const onMove = (ev) => {
      const dxCm = (ev.clientX - startX) / pxCmX;
      const dyCm = (ev.clientY - startY) / pxCmY;
      let raw = baseMar[side];
      if (side === 'left') raw += dxCm;
      else if (side === 'right') raw -= dxCm;
      else if (side === 'top') raw += dyCm;
      else if (side === 'bottom') raw -= dyCm;

      const maxVal =
        side === 'left' ? Math.max(0.5, m.wCm - baseMar.right - 4.0)
          : side === 'right' ? Math.max(0.5, m.wCm - baseMar.left - 4.0)
            : side === 'top' ? Math.max(0.5, m.hCm - baseMar.bottom - 6.0)
              : Math.max(0.5, m.hCm - baseMar.top - 6.0);

      const snapped = Math.max(0.5, Math.min(maxVal, Math.round(raw * 20) / 20));
      state.pageLayout.margins = 'custom';
      state.pageLayout.customMargins = { ...baseMar, [side]: snapped };
      applyWordPageLayout();
      updateGuideAndTip(ev, snapped);
    };

    const onUp = () => {
      handle.classList.remove('dragging');
      guide.remove();
      tip.remove();
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
      const curCm = state.pageLayout.customMargins?.[side];
      if (Number.isFinite(curCm)) {
        showToast(`Margen ${LABELS[side].toLowerCase()}: ${curCm.toFixed(2)} cm`, 'info', 1800);
      }
    };

    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  };

  el.wordRulerTop?.addEventListener('mousedown', onDown);
  el.wordRulerLeft?.addEventListener('mousedown', onDown);
}

function syncHeaderFooterMenuUi() {
  const fpd = Boolean(state.pageLayout?.firstPageDifferent);
  const eod = Boolean(state.pageLayout?.evenOddDifferent);
  if (el.btnHfFirstPageDiff) {
    el.btnHfFirstPageDiff.textContent = `${fpd ? '☑' : '☐'} Primera página diferente`;
  }
  if (el.btnHfEvenOddDiff) {
    el.btnHfEvenOddDiff.textContent = `${eod ? '☑' : '☐'} Pares e impares diferentes`;
  }
  el.btnHfEditHeaderFirst?.classList.toggle('hidden', !fpd);
  el.btnHfEditFooterFirst?.classList.toggle('hidden', !fpd);
}

function syncWordPageChromeZones() {
  if (!el.wordPreview) return;
  syncHeaderFooterMenuUi();
  const m = getEffectivePageMetrics();
  const useFirst = Boolean(state.pageLayout?.firstPageDifferent);
  const hdrKind = state.editingChrome === 'header-first' ? 'header-first' : useFirst && (state.pageLayout?.headerFirst || '').trim() ? 'header-first' : 'header';
  const ftrKind = state.editingChrome === 'footer-first' ? 'footer-first' : useFirst && (state.pageLayout?.footerFirst || '').trim() ? 'footer-first' : 'footer';
  const hdrTxt = String(hdrKind === 'header-first' ? state.pageLayout?.headerFirst || '' : state.pageLayout?.header || '');
  const ftrTxt = String(ftrKind === 'footer-first' ? state.pageLayout?.footerFirst || '' : state.pageLayout?.footer || '');

  const upsertZone = (baseKind, activeChromeKey, textVal) => {
    const id = baseKind === 'header' ? 'wordHeaderZone' : 'wordFooterZone';
    let zone = el.wordPreview.querySelector(`#${id}`);
    const shouldShow = Boolean(textVal.trim()) || state.editingChrome === activeChromeKey || (useFirst && state.editingChrome === `${baseKind}-first`);
    if (!shouldShow) {
      zone?.remove();
      return;
    }
    if (!zone) {
      zone = document.createElement('div');
      zone.id = id;
      zone.className = `word-chrome-zone word-${baseKind}-zone`;
      zone.contentEditable = 'true';
      if (baseKind === 'header') el.wordPreview.prepend(zone);
      else el.wordPreview.append(zone);
    }
    zone.dataset.chrome = activeChromeKey;
    const isFirstMode = activeChromeKey.endsWith('-first');
    zone.dataset.placeholder = isFirstMode
      ? `${baseKind === 'header' ? 'Encabezado' : 'Pie'} 1.ª página (admite {pág}, {total})...`
      : `${baseKind === 'header' ? 'Encabezado' : 'Pie de página'} (admite {pág}, {total})...`;
    zone.title = isFirstMode ? 'Editando zona exclusiva de 1.ª página' : '';
    zone.style.left = `${m.padLeftPx}px`;
    zone.style.right = `${m.padRightPx}px`;
    if (baseKind === 'header') {
      zone.style.top = '16px';
      zone.style.maxHeight = `${Math.max(28, m.padTopPx - 22)}px`;
    } else {
      zone.style.bottom = '16px';
      zone.style.maxHeight = `${Math.max(28, m.padBottomPx - 22)}px`;
    }
    if (document.activeElement !== zone && zone.textContent !== textVal) {
      zone.textContent = textVal;
    }
  };

  upsertZone('header', hdrKind, hdrTxt);
  upsertZone('footer', ftrKind, ftrTxt);
  state.lastRenderedBlockCount = el.wordPreview.children.length;
}

function activateWordChromeZone(kind) {
  state.editingChrome = kind;
  syncWordPageChromeZones();
  const targetId = kind.startsWith('header') ? 'wordHeaderZone' : 'wordFooterZone';
  const zone = el.wordPreview?.querySelector(`#${targetId}`);
  if (zone) {
    zone.focus();
    const r = document.createRange();
    r.selectNodeContents(zone);
    r.collapse(false);
    const s = window.getSelection();
    s?.removeAllRanges();
    s?.addRange(r);
  }
}

function getSectionLayout(secIdx = state.activeSectionIdx) {
  const ov = state.sectionLayouts?.[secIdx];
  return ov ? { ...state.pageLayout, ...ov } : state.pageLayout;
}

function syncWordPageBreakGuides() {
  if (!el.wordPreview) return;
  let guidesLayer = el.wordPreview.querySelector('#wordPageGuides');
  const m = getEffectivePageMetrics(state.pageLayout);
  const usableH = Math.max(240, m.hPx - m.padTopPx - m.padBottomPx);
  const totalH = el.wordPreview.scrollHeight || m.hPx;
  const estPages = Math.min(60, Math.floor((totalH - m.padTopPx) / usableH));
  if (estPages < 1) {
    guidesLayer?.remove();
    return;
  }
  if (!guidesLayer) {
    guidesLayer = document.createElement('div');
    guidesLayer.id = 'wordPageGuides';
    guidesLayer.className = 'word-page-guides';
    guidesLayer.setAttribute('contenteditable', 'false');
    guidesLayer.setAttribute('aria-hidden', 'true');
    el.wordPreview.appendChild(guidesLayer);
  }
  const bits = [];
  for (let p = 1; p <= estPages; p++) {
    const topPx = Math.round(m.padTopPx + p * usableH);
    if (topPx >= totalH - 40) break;
    bits.push(`<div class="word-page-guide" style="top:${topPx}px"><span>Fin pág. est. ${p} · Pág. ${p + 1}</span></div>`);
  }
  guidesLayer.innerHTML = bits.join('');
}

function applyWordPageLayout() {
  if (!el.wordPreview) return;
  const m = getEffectivePageMetrics(state.pageLayout);
  el.wordPreview.style.width = `${m.wPx}px`;
  el.wordPreview.style.minHeight = `${m.hPx}px`;
  el.wordPreview.style.padding = `${m.padTopPx}px ${m.padRightPx}px ${m.padBottomPx}px ${m.padLeftPx}px`;

  const hasSectionBreaks = Boolean(el.wordPreview.querySelector('.word-section-break'));
  el.wordPreview.classList.toggle('word-cols-2', !hasSectionBreaks && m.cols === 2);
  el.wordPreview.classList.toggle('word-cols-3', !hasSectionBreaks && m.cols === 3);

  // Sync per-section layouts visually inside Word View (without saving layout info to Markdown)
  el.wordPreview.querySelectorAll('.word-section-frame[data-section-idx]').forEach((secEl) => {
    const idx = Number(secEl.dataset.sectionIdx) || 0;
    const sm = getEffectivePageMetrics(getSectionLayout(idx));
    secEl.setAttribute('data-section-cols', String(sm.cols));
    secEl.classList.toggle('active-section', hasSectionBreaks && idx === state.activeSectionIdx);
    const extraSidePad = Math.max(0, sm.padLeftPx - m.padLeftPx);
    secEl.style.paddingLeft = extraSidePad ? `${extraSidePad}px` : '';
    secEl.style.paddingRight = Math.max(0, sm.padRightPx - m.padRightPx) ? `${Math.max(0, sm.padRightPx - m.padRightPx)}px` : '';
  });

  const activeM = getEffectivePageMetrics(getSectionLayout(state.activeSectionIdx));
  document.querySelectorAll('[data-page-margin]').forEach((b) => b.classList.toggle('active', b.dataset.pageMargin === activeM.marKey));
  document.querySelectorAll('[data-page-orient]').forEach((b) => b.classList.toggle('active', b.dataset.pageOrient === activeM.orientation));
  document.querySelectorAll('[data-page-size]').forEach((b) => b.classList.toggle('active', b.dataset.pageSize === activeM.sizeKey));
  document.querySelectorAll('[data-page-cols]').forEach((b) => b.classList.toggle('active', Number(b.dataset.pageCols) === activeM.cols));

  syncWordPageChromeZones();
  syncDynamicPrintPageCss();
  renderWordRulers();
  requestAnimationFrame(() => {
    renderWordRulers();
    syncWordPageBreakGuides();
  });
}

/* ==========================================================================
   Performance Engine (15k–20k Lines: Worker, Caching, Diff History, Lazy KaTeX)
   ========================================================================== */

let _mdWorker = null;
let _mdWorkerFailed = false;
let _mdWorkerSeq = 1;
const _mdWorkerPending = new Map();

function postWorkerTask(type, payload) {
  if (_mdWorkerFailed || typeof Worker === 'undefined') return Promise.resolve(null);
  try {
    if (!_mdWorker) {
      _mdWorker = new Worker('./md-worker.js');
      _mdWorker.onmessage = (e) => {
        const { id, ok, result } = e.data || {};
        const cb = _mdWorkerPending.get(id);
        if (cb) {
          _mdWorkerPending.delete(id);
          cb(ok ? result : null);
        }
      };
      _mdWorker.onerror = () => {
        _mdWorkerFailed = true;
        _mdWorkerPending.forEach((cb) => cb(null));
        _mdWorkerPending.clear();
      };
    }
    return new Promise((resolve) => {
      const id = _mdWorkerSeq++;
      const timer = setTimeout(() => {
        if (_mdWorkerPending.has(id)) {
          _mdWorkerPending.delete(id);
          resolve(null);
        }
      }, 2500);
      _mdWorkerPending.set(id, (res) => {
        clearTimeout(timer);
        resolve(res);
      });
      _mdWorker.postMessage({ id, type, payload });
    });
  } catch {
    _mdWorkerFailed = true;
    return Promise.resolve(null);
  }
}

let _cachedVendorKatexCss = '';
async function warmVendorKatexCss() {
  if (_cachedVendorKatexCss) return _cachedVendorKatexCss;
  try {
    const resp = await fetch('./vendor/katex.min.css');
    if (resp.ok) {
      const raw = await resp.text();
      // Keep complete layout rules while avoiding broken relative font URLs in standalone single-file HTML exports
      _cachedVendorKatexCss = raw.replace(/@font-face\{[^}]*\}/g, '');
    }
  } catch {}
  return _cachedVendorKatexCss;
}

function fnv1aHash(str) {
  let h = 0x811c9dc5;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(36);
}

function computeLineOffsetsFast(normalizedMd) {
  const offs = [0];
  let idx = 0;
  while (true) {
    const nxt = normalizedMd.indexOf('\n', idx);
    if (nxt === -1) break;
    offs.push(nxt + 1);
    idx = nxt + 1;
  }
  return offs;
}

function offsetToLineFast(offsets, pos) {
  if (!offsets || !offsets.length) return 0;
  let lo = 0;
  let hi = offsets.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (offsets[mid] <= pos) lo = mid + 1;
    else hi = mid - 1;
  }
  return Math.max(0, hi);
}

function hydrateMathNode(node) {
  if (!node || !node.classList?.contains('word-math-pending')) return;
  const tex = node.dataset.tex || '';
  const displayMode = node.dataset.display === '1';
  if (typeof window.katex !== 'undefined' && tex) {
    try {
      node.innerHTML = window.katex.renderToString(tex, {
        displayMode,
        throwOnError: false,
        strict: false,
      });
    } catch {}
  }
  node.classList.remove('word-math-pending');
}

function setupDeferredMathObserver() {
  if (state.deferredMathObserver) {
    state.deferredMathObserver.disconnect();
  }
  if (!el.wordPreview || typeof IntersectionObserver === 'undefined') return;
  const pending = el.wordPreview.querySelectorAll('.word-math-pending');
  if (!pending.length) return;

  state.deferredMathObserver = new IntersectionObserver(
    (entries) => {
      const visible = [];
      for (const entry of entries) {
        if (entry.isIntersecting) {
          visible.push(entry.target);
          state.deferredMathObserver?.unobserve(entry.target);
        }
      }
      if (!visible.length) return;
      requestAnimationFrame(() => {
        for (const node of visible) hydrateMathNode(node);
      });
    },
    { root: el.previewScrollArea || null, rootMargin: '600px 0px', threshold: 0.01 }
  );
  pending.forEach((n) => state.deferredMathObserver.observe(n));
}

function hydrateAllPendingMath(rootEl = el.wordPreview) {
  if (!rootEl) return;
  const nodes = rootEl.querySelectorAll('.word-math-pending');
  nodes.forEach((n) => hydrateMathNode(n));
}

function syncDynamicPrintPageCss() {
  if (!el.dynamicPrintPageCss) return;
  const m = getEffectivePageMetrics();
  const mmPerPx = 25.4 / 96;
  const wMm = (m.wPx * mmPerPx).toFixed(1);
  const hMm = (m.hPx * mmPerPx).toFixed(1);
  const tMm = (m.padTopPx * mmPerPx).toFixed(1);
  const rMm = (m.padRightPx * mmPerPx).toFixed(1);
  const bMm = (m.padBottomPx * mmPerPx).toFixed(1);
  const lMm = (m.padLeftPx * mmPerPx).toFixed(1);
  const fmtCss = (val) =>
    String(val || '')
      .trim()
      .replace(/"/g, '\\"')
      .replace(/\{p[aá]g\}/gi, '" counter(page) "')
      .replace(/\{total\}/gi, '" counter(pages) "');
  const cssHeader = fmtCss(state.pageLayout?.header);
  const cssFooter = fmtCss(state.pageLayout?.footer);
  const cssHdrFirst = fmtCss(state.pageLayout?.headerFirst);
  const cssFtrFirst = fmtCss(state.pageLayout?.footerFirst);
  const firstPageRule = state.pageLayout?.firstPageDifferent
    ? `\n@page :first {\n  @top-center { content: ${cssHdrFirst ? `"${cssHdrFirst}"` : 'none'}; font-size: 9pt; color: #64748b; }\n  @bottom-center { content: ${cssFtrFirst ? `"${cssFtrFirst}"` : 'none'}; font-size: 9pt; color: #64748b; }\n}`
    : '';

  el.dynamicPrintPageCss.textContent = `@page {
  size: ${wMm}mm ${hMm}mm;
  margin: ${tMm}mm ${rMm}mm ${bMm}mm ${lMm}mm;
  ${cssHeader ? `@top-center { content: "${cssHeader}"; font-size: 9pt; color: #64748b; font-family: ${state.docFont || 'Calibri'}, sans-serif; }` : ''}
  ${cssFooter ? `@bottom-center { content: "${cssFooter}"; font-size: 9pt; color: #64748b; font-family: ${state.docFont || 'Calibri'}, sans-serif; }` : ''}
}${firstPageRule}`;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function downloadBlob(data, filename, mime) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function insertAtCursor(textarea, snippet) {
  if (!textarea) return;
  const val = textarea.value || '';
  const isMd = textarea === el.markdownEditor;
  const active = document.activeElement === textarea;
  const rawStart = active
    ? textarea.selectionStart ?? val.length
    : isMd
      ? Math.min(val.length, state.savedMdSelection?.start ?? val.length)
      : textarea.selectionStart ?? val.length;
  const rawEnd = active
    ? textarea.selectionEnd ?? rawStart
    : isMd
      ? Math.min(val.length, state.savedMdSelection?.end ?? rawStart)
      : textarea.selectionEnd ?? rawStart;
  const start = Math.max(0, Math.min(rawStart, val.length));
  const end = Math.max(start, Math.min(rawEnd, val.length));
  textarea.value = val.slice(0, start) + snippet + val.slice(end);
  const pos = start + snippet.length;
  if (isMd) {
    state.savedMdSelection = { start: pos, end: pos };
  }
  textarea.focus();
  textarea.setSelectionRange(pos, pos);
}

function lineIndexToCharOffset(lines, lineIdx, colOffset = 0) {
  let off = 0;
  const clamped = Math.max(0, Math.min(lineIdx, lines.length));
  for (let i = 0; i < clamped; i++) {
    off += lines[i].length + 1;
  }
  if (clamped < lines.length) {
    off += Math.max(0, Math.min(colOffset, lines[clamped].length));
  }
  return off;
}

function mapVisualOffsetToMarkdownBodyOffset(mdBody, targetVisualOffset) {
  const s = String(mdBody || '');
  const target = Math.max(0, targetVisualOffset || 0);
  let vis = 0;
  let i = 0;
  while (i < s.length) {
    if (vis >= target) break;
    if (s.startsWith('**', i) || s.startsWith('__', i) || s.startsWith('~~', i)) {
      i += 2;
      continue;
    }
    if (s[i] === '*' || s[i] === '_' || s[i] === '`') {
      i += 1;
      continue;
    }
    if (s[i] === '<') {
      const tagMatch = s.slice(i).match(/^<\/?(?:u|sub|sup|br|strong|em|code|span)(?:\s+[^>]*)?>/i);
      if (tagMatch) {
        i += tagMatch[0].length;
        continue;
      }
    }
    if (s[i] === '[' && /^\[[^\]]+\]\([^)]+\)/.test(s.slice(i))) {
      i += 1;
      continue;
    }
    if (s[i] === ']' && /^\]\([^)]+\)/.test(s.slice(i))) {
      const linkTail = s.slice(i).match(/^\]\([^)]+\)/);
      if (linkTail) {
        i += linkTail[0].length;
        continue;
      }
    }
    vis += 1;
    i += 1;
  }
  return i;
}

function getActiveWordTarget() {
  const activeEditable = document.activeElement?.closest?.(
    '#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td'
  );
  if (activeEditable && el.wordPreview?.contains(activeEditable)) return activeEditable;

  const rangeNode = state.savedWordRange?.startContainer;
  if (rangeNode && el.wordPreview?.contains(rangeNode)) {
    const elNode = rangeNode.nodeType === Node.TEXT_NODE ? rangeNode.parentElement : rangeNode;
    const matched = elNode?.closest?.(
      '#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td, #wordPreview .word-block[data-block-start]'
    );
    if (matched) return matched;
  }

  if (state.activeWordLineRange && el.wordPreview) {
    const ls = state.activeWordLineRange.lineStart;
    return (
      el.wordPreview.querySelector(`.word-editable-text[data-line-start="${ls}"]`) ||
      el.wordPreview.querySelector(`.word-block[data-block-start="${ls}"]`) ||
      el.wordPreview.querySelector(`.word-table-wrap[data-line-start="${ls}"]`)
    );
  }
  return null;
}

function getWordEditableCaretOffsets(editableEl) {
  const totalLen = (editableEl?.textContent || '').length;
  if (!editableEl || !state.savedWordRange || !editableEl.contains(state.savedWordRange.startContainer)) {
    return { visualOffset: totalLen, totalLen };
  }
  try {
    const pre = document.createRange();
    pre.selectNodeContents(editableEl);
    pre.setEnd(state.savedWordRange.startContainer, state.savedWordRange.startOffset);
    return { visualOffset: pre.toString().length, totalLen };
  } catch {
    return { visualOffset: totalLen, totalLen };
  }
}

function resolveActiveMarkdownInsertOffset({ isBlock = false } = {}) {
  const md = el.markdownEditor?.value || '';
  if (!el.markdownEditor) return 0;

  if (state.lastEditorSide === 'markdown' || document.activeElement === el.markdownEditor) {
    const pos =
      document.activeElement === el.markdownEditor
        ? el.markdownEditor.selectionStart ?? md.length
        : state.savedMdSelection?.start ?? md.length;
    return Math.max(0, Math.min(pos, md.length));
  }

  const lines = md.replace(/\r\n/g, '\n').split('\n');
  const target = getActiveWordTarget();

  if (target?.classList?.contains('word-editable-text')) {
    const lineStart = Number(target.dataset.lineStart);
    const lineEnd = Number(target.dataset.lineEnd ?? lineStart);
    const blockEl = target.closest('.word-block[data-block-start]');
    const blockStart = Number(blockEl?.dataset.blockStart ?? lineStart);
    const blockEnd = Number(blockEl?.dataset.blockEnd ?? lineEnd);
    const { visualOffset, totalLen } = getWordEditableCaretOffsets(target);
    const rawLine = lines[lineStart] || '';

    if (isBlock) {
      if (!rawLine.trim() || totalLen === 0) {
        return lineIndexToCharOffset(lines, lineStart, 0);
      }
      if (visualOffset <= 0) {
        return lineIndexToCharOffset(lines, blockStart, 0);
      }
      return lineIndexToCharOffset(lines, blockEnd, lines[blockEnd]?.length || 0);
    }

    const prefix = target.dataset.mdPrefix || '';
    const suffix = target.dataset.mdSuffix || '';
    const bodyEnd = suffix && rawLine.endsWith(suffix) ? rawLine.length - suffix.length : rawLine.length;
    const mdBody = rawLine.slice(prefix.length, Math.max(prefix.length, bodyEnd));
    const bodyOff = mapVisualOffsetToMarkdownBodyOffset(mdBody, visualOffset);
    return lineIndexToCharOffset(lines, lineStart, prefix.length + bodyOff);
  }

  if (target) {
    const blk = target.closest('.word-block[data-block-start]') || target;
    const bEnd = Number(blk.dataset.blockEnd ?? blk.dataset.lineEnd ?? blk.dataset.blockStart ?? blk.dataset.lineStart);
    if (Number.isFinite(bEnd) && bEnd >= 0 && bEnd < lines.length) {
      return lineIndexToCharOffset(lines, bEnd, lines[bEnd].length);
    }
  }

  if (state.activeWordLineRange && Number.isFinite(state.activeWordLineRange.lineEnd)) {
    const lEnd = Math.max(0, Math.min(state.activeWordLineRange.lineEnd, lines.length - 1));
    return lineIndexToCharOffset(lines, lEnd, lines[lEnd]?.length || 0);
  }

  return Math.max(0, Math.min(state.savedMdSelection?.start ?? md.length, md.length));
}

function insertMarkdownSnippetAtActiveCursor(snippet, { mode = 'auto', immediateHistory = true } = {}) {
  if (!el.markdownEditor) return;
  const raw = String(snippet ?? '');
  const isBlock =
    mode === 'block' ||
    (mode === 'auto' && (/^\s*(<svg\b|!\[|\$\$|---|>\s|\||#{1,6}\s)/m.test(raw) || raw.includes('\n')));

  // 1. Markdown pane active -> insert directly at saved/live Markdown caret
  if (state.lastEditorSide === 'markdown' || document.activeElement === el.markdownEditor) {
    if (isBlock && el.markdownEditor) {
      const ta = el.markdownEditor;
      const val = ta.value || '';
      const active = document.activeElement === ta;
      const start = Math.max(
        0,
        Math.min(active ? ta.selectionStart ?? val.length : state.savedMdSelection?.start ?? val.length, val.length)
      );
      const end = Math.max(
        start,
        Math.min(active ? ta.selectionEnd ?? start : state.savedMdSelection?.end ?? start, val.length)
      );
      const before = val.slice(0, start);
      const after = val.slice(end);
      const cleanRaw = raw.replace(/^\n+|\n+$/g, '');
      const lead = before.length === 0 ? '' : before.endsWith('\n\n') ? '' : before.endsWith('\n') ? '\n' : '\n\n';
      const trail = after.length === 0 ? '' : after.startsWith('\n\n') ? '' : after.startsWith('\n') ? '\n' : '\n\n';
      insertAtCursor(ta, `${lead}${cleanRaw}${trail}`);
    } else {
      insertAtCursor(el.markdownEditor, raw);
    }
    updateEditorAndPreview({ immediateHistory });
    return;
  }

  // 2. Word pane active -> resolve Word caret / active block
  const target = getActiveWordTarget();

  // Table cell + inline snippet: insert cleanly in-cell
  if (target && target.closest?.('.word-table') && !isBlock && (target.tagName === 'TH' || target.tagName === 'TD')) {
    target.focus();
    if (state.savedWordRange && target.contains(state.savedWordRange.commonAncestorContainer)) {
      const s = window.getSelection();
      s?.removeAllRanges();
      s?.addRange(state.savedWordRange);
    }
    document.execCommand('insertText', false, raw);
    syncWordTableToMarkdown(target.closest('.word-table-wrap'));
    updateEditorAndPreview({ immediateHistory });
    return;
  }

  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');

  if (!isBlock) {
    const pos = resolveActiveMarkdownInsertOffset({ isBlock: false });
    const md = el.markdownEditor.value || '';
    el.markdownEditor.value = md.slice(0, pos) + raw + md.slice(pos);
    state.savedMdSelection = { start: pos + raw.length, end: pos + raw.length };
    const lineNum = el.markdownEditor.value.slice(0, pos + raw.length).split('\n').length - 1;
    state.activeWordLineRange = { lineStart: lineNum, lineEnd: lineNum, kind: target?.dataset?.blockKind || 'paragraph' };
    state.savedWordRange = null;
    updateEditorAndPreview({ immediateHistory });
    return;
  }

  // Block snippet insertion in Word view
  const cleanLines = raw.replace(/^\n+|\n+$/g, '').split('\n');

  if (target?.classList?.contains('word-editable-text')) {
    const lineStart = Number(target.dataset.lineStart);
    const lineEnd = Number(target.dataset.lineEnd ?? lineStart);
    const blockEl = target.closest('.word-block[data-block-start]');
    const blockStart = Number(blockEl?.dataset.blockStart ?? lineStart);
    const blockEnd = Number(blockEl?.dataset.blockEnd ?? lineEnd);
    const kind = target.dataset.blockKind || 'paragraph';
    const { visualOffset, totalLen } = getWordEditableCaretOffsets(target);
    const rawLine = lines[lineStart] || '';

    let nextLineIdx = lineStart;
    if (!rawLine.trim() || totalLen === 0) {
      lines.splice(lineStart, Math.max(1, lineEnd - lineStart + 1), ...cleanLines);
      nextLineIdx = lineStart + cleanLines.length - 1;
    } else if (visualOffset <= 0) {
      lines.splice(blockStart, 0, ...cleanLines, '');
      nextLineIdx = blockStart + cleanLines.length - 1;
    } else if (
      visualOffset < totalLen &&
      kind === 'paragraph' &&
      !target.closest('.ws-list-bullet, .ws-list-num, .ws-task-row')
    ) {
      const prefix = target.dataset.mdPrefix || '';
      const suffix = target.dataset.mdSuffix || '';
      const bodyEnd = suffix && rawLine.endsWith(suffix) ? rawLine.length - suffix.length : rawLine.length;
      const mdBody = rawLine.slice(prefix.length, Math.max(prefix.length, bodyEnd));
      const splitAt = mapVisualOffsetToMarkdownBodyOffset(mdBody, visualOffset);
      const leftBody = mdBody.slice(0, splitAt).trimEnd();
      const rightBody = mdBody.slice(splitAt).trimStart();
      if (leftBody && rightBody) {
        const replacement = [`${prefix}${leftBody}${suffix}`, '', ...cleanLines, '', `${prefix}${rightBody}${suffix}`];
        lines.splice(lineStart, Math.max(1, lineEnd - lineStart + 1), ...replacement);
        nextLineIdx = lineStart + 2 + cleanLines.length - 1;
      } else {
        const afterBlock = lines[blockEnd + 1] !== undefined && lines[blockEnd + 1].trim() === '' ? cleanLines : ['', ...cleanLines];
        lines.splice(blockEnd + 1, 0, ...afterBlock);
        nextLineIdx = blockEnd + afterBlock.length;
      }
    } else {
      const insertLines = ['', ...cleanLines];
      if (lines[blockEnd + 1] !== undefined && lines[blockEnd + 1].trim() !== '') insertLines.push('');
      lines.splice(blockEnd + 1, 0, ...insertLines);
      nextLineIdx = blockEnd + 1 + cleanLines.length;
    }

    el.markdownEditor.value = lines.join('\n');
    const mdPos = lineIndexToCharOffset(lines, nextLineIdx, lines[nextLineIdx]?.length || 0);
    state.savedMdSelection = { start: mdPos, end: mdPos };
    state.activeWordLineRange = { lineStart: nextLineIdx, lineEnd: nextLineIdx, kind: 'raw' };
    state.savedWordRange = null;
    updateEditorAndPreview({ immediateHistory });
    return;
  }

  const blk = target?.closest?.('.word-block[data-block-start]') || target;
  const bEnd = blk ? Number(blk.dataset.blockEnd ?? blk.dataset.lineEnd ?? blk.dataset.blockStart ?? blk.dataset.lineStart) : NaN;
  const fallbackEnd = Number.isFinite(bEnd)
    ? bEnd
    : state.activeWordLineRange && Number.isFinite(state.activeWordLineRange.lineEnd)
      ? state.activeWordLineRange.lineEnd
      : null;

  if (fallbackEnd !== null && fallbackEnd >= 0 && fallbackEnd < lines.length) {
    const insertLines = ['', ...cleanLines];
    if (lines[fallbackEnd + 1] !== undefined && lines[fallbackEnd + 1].trim() !== '') insertLines.push('');
    lines.splice(fallbackEnd + 1, 0, ...insertLines);
    const nextLineIdx = fallbackEnd + 1 + cleanLines.length;
    el.markdownEditor.value = lines.join('\n');
    const mdPos = lineIndexToCharOffset(lines, nextLineIdx, lines[nextLineIdx]?.length || 0);
    state.savedMdSelection = { start: mdPos, end: mdPos };
    state.activeWordLineRange = { lineStart: nextLineIdx, lineEnd: nextLineIdx, kind: 'raw' };
    state.savedWordRange = null;
    updateEditorAndPreview({ immediateHistory });
    return;
  }

  insertAtCursor(el.markdownEditor, raw.startsWith('\n') ? raw : `\n${raw}\n`);
  updateEditorAndPreview({ immediateHistory });
}

function readBytesToDataUrl(bytes, ext) {
  const mimeMap = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    webp: 'image/webp',
    svg: 'image/svg+xml',
  };
  const mime = mimeMap[(ext || '').toLowerCase()] || 'image/png';
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return `data:${mime};base64,${btoa(bin)}`;
}

/* ==========================================================================
   Style Toolbar Manipulation
   ========================================================================== */

function renumberMarkdownNumberedHeadings(md) {
  const lines = String(md || '').replace(/\r\n/g, '\n').split('\n');
  const counters = [0, 0, 0, 0];
  let inFence = false;

  for (let i = 0; i < lines.length; i++) {
    const tr = lines[i].trim();
    if (/^(```|~~~)/.test(tr)) {
      inFence = !inFence;
      continue;
    }
    if (inFence) continue;
    const hm = tr.match(/^(#{1,4})\s+(.+)$/);
    if (!hm) continue;
    const lvl = hm[1].length;
    const { text, styleKey, rawSuffix } = parseStyleAttr(hm[2]);
    const parsedNum = parseNumberedHeadingPrefix(text);
    const stDef = styleKey ? state.stylesRegistry.find((s) => s.key === styleKey) : null;
    const isNumStyle = Boolean(
      (styleKey && /^Titulo[1-4]-Num$/.test(styleKey)) || stDef?.numberedHeading
    );
    if (!parsedNum && !isNumStyle) continue;

    for (let k = 0; k < lvl - 1; k++) {
      if (counters[k] === 0) counters[k] = 1;
    }
    counters[lvl - 1] += 1;
    for (let k = lvl; k < 4; k++) counters[k] = 0;

    const newPrefix = `${counters.slice(0, lvl).join('.')}. `;
    const body = parsedNum ? parsedNum.rest : text;
    const suffixOut = styleKey && /^Titulo[1-4]-Num$/.test(styleKey) ? '' : rawSuffix;
    lines[i] = `${hm[1]} ${newPrefix}${body}${suffixOut}`;
  }

  return lines.join('\n');
}

function transformLineToStyle(rawLine, targetKey) {
  let clean = rawLine.trim();
  if (!clean) clean = 'Texto de ejemplo';

  // Strip existing heading hashes, outline numbering prefix, list markers, and trailing {.Style}
  clean = clean
    .replace(/\s+\{\.([A-Za-z0-9_-]+)\}\s*$/, '')
    .replace(/^#{1,4}\s+/, '')
    .replace(/^[-*+]\s+/, '')
    .replace(/^\d+[.)]\s+/, '')
    .trim();
  const parsedOutline = parseNumberedHeadingPrefix(clean);
  if (parsedOutline) clean = parsedOutline.rest || 'Título';

  const stDef = state.stylesRegistry.find((s) => s.key === targetKey);
  if (targetKey === 'Titulo') return `# ${clean} {.Titulo}`;
  if (/^Titulo([1-4])-Num$/.test(targetKey)) {
    const lvl = Number(RegExp.$1);
    return `${'#'.repeat(lvl)} ${Array.from({ length: lvl }, () => '1').join('.')}. ${clean}`;
  }
  if (stDef?.kind === 'heading' && stDef.numberedHeading) {
    const lvl = Math.max(1, Math.min(4, stDef.level || 1));
    return `${'#'.repeat(lvl)} ${Array.from({ length: lvl }, () => '1').join('.')}. ${clean} {.${targetKey}}`;
  }
  if (targetKey === 'Titulo1') return `# ${clean}`;
  if (targetKey === 'Titulo2') return `## ${clean}`;
  if (targetKey === 'Titulo3') return `### ${clean}`;
  if (targetKey === 'Titulo4') return `#### ${clean}`;
  if (targetKey === 'Normal') return clean;
  if (targetKey === 'Parrafo-lista') return `- ${clean}`;
  if (targetKey === 'Parrafo-lista-Rev' || targetKey === 'Parrafo-lista-OK') {
    return `- ${clean} {.${targetKey}}`;
  }
  if (targetKey === 'Parrafo-numerado') return `1. ${clean}`;
  if (targetKey === 'Parrafo-numerado-Rev' || targetKey === 'Parrafo-numerado-OK') {
    return `1. ${clean} {.${targetKey}}`;
  }
  return `${clean} {.${targetKey}}`;
}

function getSelectedWordTextBlocks() {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0 || !el.wordPreview) return [];
  const range = sel.getRangeAt(0);
  if (!el.wordPreview.contains(range.commonAncestorContainer)) return [];

  const all = Array.from(el.wordPreview.querySelectorAll('.word-editable-text[data-line-start]'));
  const hits = all.filter((node) => {
    try {
      return range.intersectsNode(node);
    } catch {
      return false;
    }
  });
  if (hits.length > 0) return hits;

  const anchorEl =
    sel.anchorNode?.nodeType === Node.TEXT_NODE ? sel.anchorNode.parentElement : sel.anchorNode;
  const single = anchorEl?.closest?.('#wordPreview .word-editable-text[data-line-start]');
  return single ? [single] : [];
}

function getSelectedTableCells() {
  if (!el.wordPreview) return [];
  return Array.from(el.wordPreview.querySelectorAll('.word-table .wt-cell-selected'));
}

function applyTextColorToSelection(colorValue) {
  const ta = el.markdownEditor;
  const selCells = getSelectedTableCells();
  if (selCells.length > 0) {
    const tableWrap = selCells[0].closest('.word-table-wrap');
    const hex = colorValue === 'clear' ? null : colorValue;
    for (const cell of selCells) {
      const mdCell = domNodeToInlineMarkdown(cell)
        .replace(/<\/?span(?:\s+style=["'][^"']*["'])?>/gi, '')
        .trim();
      const nextMd = hex && mdCell ? `<span style="color:${hex}">${mdCell}</span>` : mdCell;
      cell.innerHTML = nextMd ? renderInlineMarkdownWithKatex(nextMd) : '';
    }
    if (tableWrap) syncWordTableToMarkdown(tableWrap);
    recordHistorySnapshot({ immediate: true });
    return;
  }

  let selWordBlocks = getSelectedWordTextBlocks();
  let activeWordEl =
    document.activeElement?.closest?.(
      '#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td'
    ) || selWordBlocks[0];

  if (
    !activeWordEl &&
    state.lastEditorSide === 'word' &&
    state.savedWordRange &&
    el.wordPreview?.contains(state.savedWordRange.commonAncestorContainer) &&
    !state.savedWordRange.collapsed
  ) {
    const sc =
      state.savedWordRange.startContainer.nodeType === Node.TEXT_NODE
        ? state.savedWordRange.startContainer.parentElement
        : state.savedWordRange.startContainer;
    activeWordEl = sc?.closest?.(
      '#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td'
    );
    if (activeWordEl) {
      activeWordEl.focus();
      const s = window.getSelection();
      s?.removeAllRanges();
      s?.addRange(state.savedWordRange);
      selWordBlocks = getSelectedWordTextBlocks();
    }
  }

  if (activeWordEl) {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed) {
      showToast('Selecciona el texto dentro del documento al que quieres aplicar color', 'info');
      return;
    }
    try {
      document.execCommand('styleWithCSS', false, true);
    } catch {}
    const hex = colorValue === 'clear' ? '#111827' : colorValue;
    document.execCommand('foreColor', false, hex);

    const tableCell = activeWordEl.closest('.word-table th, .word-table td');
    if (tableCell) {
      const tableWrap = tableCell.closest('.word-table-wrap');
      if (tableWrap) syncWordTableToMarkdown(tableWrap);
    } else if (selWordBlocks.length > 1) {
      syncAllWordBlocksToMarkdown();
    } else {
      syncWordEditableToMarkdown(activeWordEl);
    }
    recordHistorySnapshot({ immediate: true });
    return;
  }

  const start = ta === document.activeElement ? ta.selectionStart ?? 0 : state.savedMdSelection?.start ?? 0;
  const end = ta === document.activeElement ? ta.selectionEnd ?? 0 : state.savedMdSelection?.end ?? 0;
  if (start === end) {
    showToast('Selecciona primero las palabras a colorear', 'info');
    return;
  }

  const selText = ta.value.slice(start, end);
  const stripped = selText.replace(/<\/?span(?:\s+style=["'][^"']*["'])?>/gi, '');
  const replacement =
    colorValue === 'clear'
      ? stripped
      : `<span style="color:${colorValue}">${stripped}</span>`;

  ta.value = ta.value.slice(0, start) + replacement + ta.value.slice(end);
  state.savedMdSelection = { start, end: start + replacement.length };
  ta.focus();
  ta.setSelectionRange(start, start + replacement.length);
  updateEditorAndPreview({ immediateHistory: true });
}

function parseSafeInlineSpanCss(styleRaw) {
  const parts = [];
  let hasAny = false;
  for (const decl of String(styleRaw || '').split(';')) {
    const colon = decl.indexOf(':');
    if (colon === -1) continue;
    const prop = decl.slice(0, colon).trim().toLowerCase();
    const val = decl.slice(colon + 1).trim();
    if (!val) continue;
    if (prop === 'color' && /^(#[0-9a-f]{3,8}|red|green|blue|black)$/i.test(val)) {
      parts.push(`color:${val}`);
      hasAny = true;
    } else if (prop === 'font-family') {
      const clean = val.split(',')[0].replace(/^['"]|['"]$/g, '').trim();
      if (clean && /^[A-Za-z0-9 _-]+$/.test(clean)) {
        parts.push(`font-family:'${clean}',sans-serif`);
        hasAny = true;
      }
    } else if (prop === 'font-size') {
      const m = val.match(/^(\d+(?:\.\d+)?)\s*(pt|px)$/i);
      if (m) {
        const num = parseFloat(m[1]);
        const unit = m[2].toLowerCase();
        if (Number.isFinite(num) && num >= 6 && num <= 72) {
          parts.push(`font-size:${num}${unit}`);
          hasAny = true;
        }
      }
    }
  }
  return hasAny ? parts.join(';') : null;
}

function setSelectValueWithFallback(selectEl, val) {
  if (!selectEl) return;
  const str = String(val);
  if (!Array.from(selectEl.options).some((o) => o.value === str)) {
    const opt = document.createElement('option');
    opt.value = str;
    opt.textContent = str;
    selectEl.appendChild(opt);
  }
  selectEl.value = str;
}

function applyDocumentBaseTypography(fontFamily = state.docFont, sizePt = state.docFontSizePt) {
  const cleanFont =
    fontFamily && /^[A-Za-z0-9 _-]+$/.test(fontFamily.trim()) ? fontFamily.trim() : 'Calibri';
  const clampedPt = Math.max(8, Math.min(72, Math.round((Number(sizePt) || 11) * 2) / 2));
  state.docFont = cleanFont;
  state.docFontSizePt = clampedPt;

  setSelectValueWithFallback(el.fontFamilySelect, cleanFont);
  setSelectValueWithFallback(el.fontSizeSelect, clampedPt);

  if (el.wordPreview) {
    el.wordPreview.style.fontFamily = `'${cleanFont}', 'Calibri', 'Segoe UI', sans-serif`;
    el.wordPreview.style.fontSize = `${clampedPt}pt`;
  }

  const bodyKeys = new Set([
    'Normal',
    'Normal-Rev',
    'Normal-OK',
    'Parrafo-lista',
    'Parrafo-lista-Rev',
    'Parrafo-lista-OK',
    'Parrafo-numerado',
    'Parrafo-numerado-Rev',
    'Parrafo-numerado-OK',
  ]);
  for (const st of state.stylesRegistry) {
    if (bodyKeys.has(st.key)) {
      st.sizePt = clampedPt;
      st.fontFamily = cleanFont;
    }
  }
  syncDynamicStylesCss();
  renderStylesSidePane();
}

function updateStyleAttrWithProp(styleAttr, { fontFamily = null, fontSizePt = null } = {}) {
  const map = {};
  for (const decl of String(styleAttr || '').split(';')) {
    const c = decl.indexOf(':');
    if (c === -1) continue;
    const k = decl.slice(0, c).trim().toLowerCase();
    const v = decl.slice(c + 1).trim();
    if (k && v) map[k] = v;
  }
  if (fontFamily) map['font-family'] = fontFamily;
  if (fontSizePt) map['font-size'] = `${fontSizePt}pt`;
  return Object.entries(map)
    .map(([k, v]) => `${k}:${v}`)
    .join(';');
}

function syncFontRibbonFromCursor() {
  const sel = window.getSelection();
  const anchorEl =
    sel?.anchorNode?.nodeType === Node.TEXT_NODE ? sel.anchorNode.parentElement : sel?.anchorNode;
  const inWord = anchorEl?.closest?.('#wordPreview');
  if (!inWord) return;
  const spanEl = anchorEl.closest('span[style]');
  const blockEl = anchorEl.closest('.word-block');
  if (spanEl?.style?.fontFamily) {
    const f = spanEl.style.fontFamily.split(',')[0].replace(/^['"]|['"]$/g, '').trim();
    if (f) setSelectValueWithFallback(el.fontFamilySelect, f);
  } else {
    setSelectValueWithFallback(el.fontFamilySelect, state.docFont);
  }
  if (spanEl?.style?.fontSize) {
    const mPt = spanEl.style.fontSize.match(/^(\d+(?:\.\d+)?)pt$/i);
    const mPx = spanEl.style.fontSize.match(/^(\d+(?:\.\d+)?)px$/i);
    const pt = mPt ? parseFloat(mPt[1]) : mPx ? Math.round(parseFloat(mPx[1]) * 0.75 * 2) / 2 : NaN;
    if (Number.isFinite(pt)) setSelectValueWithFallback(el.fontSizeSelect, pt);
  } else if (blockEl) {
    const cls = Array.from(blockEl.classList).find((c) => c.startsWith('ws-'));
    const sKey = cls ? cls.slice(3) : null;
    const st = sKey ? state.stylesRegistry.find((s) => s.key === sKey) : null;
    setSelectValueWithFallback(el.fontSizeSelect, st?.sizePt || state.docFontSizePt);
  }
}

function applyTypographySelectionOrDoc({ fontFamily = null, fontSizePt = null } = {}) {
  const selCells = getSelectedTableCells();
  if (selCells.length > 0) {
    const tableWrap = selCells[0].closest('.word-table-wrap');
    for (const cell of selCells) {
      let cur = domNodeToInlineMarkdown(cell).trim();
      if (!cur) continue;
      const fullSpan = cur.match(/^<span\s+style=["']([^"']+)["']\s*>([\s\S]*)<\/span>$/i);
      if (fullSpan) {
        cur = `<span style="${updateStyleAttrWithProp(fullSpan[1], { fontFamily, fontSizePt })}">${fullSpan[2]}</span>`;
      } else {
        cur = `<span style="${updateStyleAttrWithProp('', { fontFamily, fontSizePt })}">${cur}</span>`;
      }
      cell.innerHTML = renderInlineMarkdownWithKatex(cur);
    }
    if (tableWrap) syncWordTableToMarkdown(tableWrap);
    recordHistorySnapshot({ immediate: true });
    return;
  }

  const ta = el.markdownEditor;
  const mdStart = ta === document.activeElement ? ta.selectionStart ?? 0 : state.savedMdSelection?.start ?? 0;
  const mdEnd = ta === document.activeElement ? ta.selectionEnd ?? 0 : state.savedMdSelection?.end ?? 0;
  if (state.lastEditorSide === 'markdown' && mdEnd > mdStart) {
    const selText = ta.value.slice(mdStart, mdEnd);
    const fullSpan = selText.match(/^<span\s+style=["']([^"']+)["']\s*>([\s\S]*)<\/span>$/i);
    const replacement = fullSpan
      ? `<span style="${updateStyleAttrWithProp(fullSpan[1], { fontFamily, fontSizePt })}">${fullSpan[2]}</span>`
      : `<span style="${updateStyleAttrWithProp('', { fontFamily, fontSizePt })}">${selText}</span>`;
    ta.value = ta.value.slice(0, mdStart) + replacement + ta.value.slice(mdEnd);
    ta.focus();
    ta.setSelectionRange(mdStart, mdStart + replacement.length);
    state.savedMdSelection = { start: mdStart, end: mdStart + replacement.length };
    updateEditorAndPreview({ immediateHistory: true });
    return;
  }

  let activeRange = null;
  const liveSel = window.getSelection();
  if (liveSel && liveSel.rangeCount > 0 && !liveSel.isCollapsed && el.wordPreview?.contains(liveSel.getRangeAt(0).commonAncestorContainer)) {
    activeRange = liveSel.getRangeAt(0);
  } else if (state.savedWordRange && el.wordPreview?.contains(state.savedWordRange.commonAncestorContainer) && !state.savedWordRange.collapsed) {
    activeRange = state.savedWordRange;
  }

  if (activeRange) {
    const startEl =
      activeRange.startContainer.nodeType === Node.TEXT_NODE ? activeRange.startContainer.parentElement : activeRange.startContainer;
    const endEl =
      activeRange.endContainer.nodeType === Node.TEXT_NODE ? activeRange.endContainer.parentElement : activeRange.endContainer;
    const startBlock = startEl?.closest?.('.word-editable-text, .word-table th, .word-table td');
    const endBlock = endEl?.closest?.('.word-editable-text, .word-table th, .word-table td');

    if (startBlock && startBlock === endBlock) {
      const parentSpan = startEl?.closest?.('span[style]');
      if (parentSpan && parentSpan === endEl?.closest?.('span[style]') && parentSpan.textContent === activeRange.toString()) {
        if (fontFamily) parentSpan.style.fontFamily = `'${fontFamily}', sans-serif`;
        if (fontSizePt) parentSpan.style.fontSize = `${fontSizePt}pt`;
        state.savedWordRange = activeRange.cloneRange();
      } else {
        const frag = activeRange.extractContents();
        const span = document.createElement('span');
        if (fontFamily) span.style.fontFamily = `'${fontFamily}', sans-serif`;
        if (fontSizePt) span.style.fontSize = `${fontSizePt}pt`;
        span.appendChild(frag);
        activeRange.insertNode(span);
        const nr = document.createRange();
        nr.selectNodeContents(span);
        const s = window.getSelection();
        s?.removeAllRanges();
        s?.addRange(nr);
        state.savedWordRange = nr.cloneRange();
      }

      const cell = startBlock.closest('.word-table th, .word-table td');
      if (cell) {
        const tw = cell.closest('.word-table-wrap');
        if (tw) syncWordTableToMarkdown(tw);
      } else {
        syncWordEditableToMarkdown(startBlock);
      }
      recordHistorySnapshot({ immediate: true });
      return;
    }

    const allEditables = Array.from(el.wordPreview.querySelectorAll('.word-editable-text[data-line-start]')).filter((n) => {
      try {
        return activeRange.intersectsNode(n);
      } catch {
        return false;
      }
    });
    if (allEditables.length > 0) {
      for (const ed of allEditables) {
        const span = document.createElement('span');
        if (fontFamily) span.style.fontFamily = `'${fontFamily}', sans-serif`;
        if (fontSizePt) span.style.fontSize = `${fontSizePt}pt`;
        while (ed.firstChild) span.appendChild(ed.firstChild);
        ed.appendChild(span);
      }
      syncAllWordBlocksToMarkdown();
      recordHistorySnapshot({ immediate: true });
      return;
    }
  }

  applyDocumentBaseTypography(
    fontFamily || state.docFont,
    fontSizePt || state.docFontSizePt
  );
  const label = fontFamily ? `Fuente del documento: ${fontFamily}` : `Tamaño base del documento: ${fontSizePt} pt`;
  showToast(label, 'success', 2200);
}

function applyWordStyleToSelection(styleKey) {
  const ta = el.markdownEditor;
  const wordSel = window.getSelection();
  const selWordBlocks = getSelectedWordTextBlocks();
  const activeWordCell = document.activeElement?.closest?.('#wordPreview .word-table th, #wordPreview .word-table td');
  const hasSingleWordSpanSelection = Boolean(
    selWordBlocks.length === 1 && wordSel && !wordSel.isCollapsed && selWordBlocks[0].contains(wordSel.anchorNode)
  );
  const hasCellSelection = Boolean(
    activeWordCell && wordSel && !wordSel.isCollapsed && activeWordCell.contains(wordSel.anchorNode)
  );

  // If user selected specific words inside a paragraph/cell and clicked Normal-Rev / Normal-OK, color ONLY selected text
  if ((styleKey === 'Normal-Rev' || styleKey === 'Normal-OK') && (hasSingleWordSpanSelection || hasCellSelection || getSelectedTableCells().length > 0)) {
    applyTextColorToSelection(styleKey === 'Normal-Rev' ? '#dc2626' : '#15803d');
    return;
  }

  // If in Markdown editor and user selected part of a line (less than full line) with Normal-Rev / Normal-OK
  if (document.activeElement === ta && (styleKey === 'Normal-Rev' || styleKey === 'Normal-OK')) {
    const s = ta.selectionStart ?? 0;
    const e = ta.selectionEnd ?? 0;
    if (e > s && !ta.value.slice(s, e).includes('\n')) {
      const ls = ta.value.lastIndexOf('\n', s - 1) + 1;
      let le = ta.value.indexOf('\n', e);
      if (le === -1) le = ta.value.length;
      if (e - s < le - ls) {
        applyTextColorToSelection(styleKey === 'Normal-Rev' ? '#dc2626' : '#15803d');
        return;
      }
    }
  }

  // Multi-paragraph or single-paragraph selection in Word preview
  let wordTargets = selWordBlocks;
  if (!wordTargets.length && state.activeWordLineRange && document.activeElement !== ta) {
    const fallbackNode = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${state.activeWordLineRange.lineStart}"]`);
    if (fallbackNode) wordTargets = [fallbackNode];
  }

  if (wordTargets.length > 0) {
    const lines = (ta.value || '').replace(/\r\n/g, '\n').split('\n');
    const touched = new Set();
    const firstStart = Number(wordTargets[0].dataset.lineStart);
    for (const node of wordTargets) {
      const ls = Number(node.dataset.lineStart);
      const le = Number(node.dataset.lineEnd ?? ls);
      for (let idx = ls; idx <= le && idx < lines.length; idx++) {
        if (touched.has(idx)) continue;
        touched.add(idx);
        if (lines[idx].trim() || ls === le) {
          lines[idx] = transformLineToStyle(lines[idx], styleKey);
        }
      }
    }
    const stTarget = state.stylesRegistry.find((s) => s.key === styleKey);
    const shouldRenumber = Boolean(/^Titulo[1-4]-Num$/.test(styleKey) || stTarget?.numberedHeading);
    ta.value = shouldRenumber ? renumberMarkdownNumberedHeadings(lines.join('\n')) : lines.join('\n');
    state.wordDirtyNeedsReindex = false;
    updateEditorAndPreview({ immediateHistory: true });
    const targetNode = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${firstStart}"]`);
    if (targetNode) {
      targetNode.focus();
      state.activeWordLineRange = {
        lineStart: firstStart,
        lineEnd: Number(targetNode.dataset.lineEnd ?? firstStart),
        kind: targetNode.dataset.blockKind || 'paragraph',
      };
    }
    return;
  }

  const text = ta.value;
  const selStart = ta.selectionStart ?? 0;
  const selEnd = ta.selectionEnd ?? 0;

  const lineStart = text.lastIndexOf('\n', selStart - 1) + 1;
  let lineEnd = text.indexOf('\n', selEnd);
  if (lineEnd === -1) lineEnd = text.length;

  const selectedBlock = text.slice(lineStart, lineEnd);
  const transformed = selectedBlock
    .split('\n')
    .map((ln) => (ln.trim() ? transformLineToStyle(ln, styleKey) : ln))
    .join('\n');

  const stTarget = state.stylesRegistry.find((s) => s.key === styleKey);
  const nextText = text.slice(0, lineStart) + transformed + text.slice(lineEnd);
  ta.value = /^Titulo[1-4]-Num$/.test(styleKey) || stTarget?.numberedHeading
    ? renumberMarkdownNumberedHeadings(nextText)
    : nextText;
  ta.focus();
  ta.setSelectionRange(lineStart, lineStart + transformed.length);
  updateEditorAndPreview({ immediateHistory: true });
}

/* ==========================================================================
   Word-Faithful Markdown + KaTeX Preview Renderer & Math Span Indexer
   ========================================================================== */

/**
 * Scan Markdown for all $...$ and $$...$$ spans with exact character offsets,
 * skipping fenced code blocks, inline code spans, and escaped dollar signs.
 */
function findAllMathSpans(md) {
  const src = (md || '').replace(/\r\n/g, '\n');
  const spans = [];
  const len = src.length;
  let i = 0;
  let inFence = false;
  let fenceChar = '';
  let fenceLen = 0;

  const isLineStart = (idx) => idx === 0 || src[idx - 1] === '\n';

  while (i < len) {
    if (isLineStart(i)) {
      const lineEnd = src.indexOf('\n', i);
      const line = lineEnd === -1 ? src.slice(i) : src.slice(i, lineEnd);
      const fm = line.match(/^\s{0,3}(`{3,}|~{3,})/);
      if (!inFence && fm) {
        inFence = true;
        fenceChar = fm[1][0];
        fenceLen = fm[1].length;
        i = lineEnd === -1 ? len : lineEnd + 1;
        continue;
      }
      if (inFence) {
        const closeRe = new RegExp(`^\\s{0,3}${fenceChar}{${fenceLen},}\\s*$`);
        if (closeRe.test(line)) {
          inFence = false;
        }
        i = lineEnd === -1 ? len : lineEnd + 1;
        continue;
      }
    }

    const ch = src[i];
    if (ch === '\\') {
      i += 2;
      continue;
    }

    // Skip inline code `...`
    if (ch === '`') {
      let tickCount = 0;
      while (i + tickCount < len && src[i + tickCount] === '`') tickCount++;
      const closeIdx = src.indexOf('`'.repeat(tickCount), i + tickCount);
      if (closeIdx !== -1 && !src.slice(i + tickCount, closeIdx).includes('\n')) {
        i = closeIdx + tickCount;
        continue;
      }
      i += tickCount;
      continue;
    }

    // Display math $$...$$
    if (ch === '$' && src[i + 1] === '$') {
      let j = i + 2;
      let foundClose = -1;
      while (j < len - 1) {
        if (src[j] === '\\') {
          j += 2;
          continue;
        }
        if (src[j] === '$' && src[j + 1] === '$') {
          foundClose = j;
          break;
        }
        j++;
      }
      if (foundClose !== -1) {
        spans.push({
          start: i,
          end: foundClose + 2,
          innerStart: i + 2,
          innerEnd: foundClose,
          display: true,
          tex: src.slice(i + 2, foundClose).trim(),
        });
        i = foundClose + 2;
        continue;
      }
      i += 2;
      continue;
    }

    // Inline math $...$
    if (ch === '$') {
      const next = src[i + 1];
      if (!next || /\s/.test(next) || next === '\n') {
        i++;
        continue;
      }
      let j = i + 1;
      let foundClose = -1;
      while (j < len) {
        if (src[j] === '\\') {
          j += 2;
          continue;
        }
        if (src[j] === '\n') break;
        if (src[j] === '$') {
          const prevChar = src[j - 1];
          const afterChar = src[j + 1];
          // Must not have whitespace just before closing $ unless single-char check failed; and don't match currency before digit
          if (!/\s/.test(prevChar) && (!afterChar || !/\d/.test(afterChar))) {
            foundClose = j;
          }
          break;
        }
        j++;
      }
      if (foundClose !== -1) {
        spans.push({
          start: i,
          end: foundClose + 1,
          innerStart: i + 1,
          innerEnd: foundClose,
          display: false,
          tex: src.slice(i + 1, foundClose).trim(),
        });
        i = foundClose + 1;
        continue;
      }
    }

    i++;
  }
  return spans;
}

function renderInlineMarkdownWithKatex(text, eqCtx = null) {
  const katexOk = typeof window.katex !== 'undefined';
  const tokens = [];
  const makeTok = (i) => `DOCXMDINLINE${i}END`;

  // 1. Protect backslash escapes (\*, \_, \\, \`, \#, \[, \], \!, \$, etc.) first
  let safe = (text || '').replace(/\\([\\`*_{}[\]()#+\-.!|$<>~])/g, (_, ch) => {
    const idx = tokens.length;
    tokens.push({ type: 'literal', text: ch });
    return makeTok(idx);
  });

  // 2. Protect $...$ inline math
  safe = safe.replace(/(?<!\\)\$(?!\s)([^\n$]*?[^\s\\])\$(?!\d)|(?<!\\)\$([^\s$\\])\$(?!\d)/g, (m, g1, g2) => {
    const tex = (g1 ?? g2 ?? '').trim();
    let span = null;
    if (eqCtx && eqCtx.spans) {
      while (eqCtx.cursor < eqCtx.spans.length) {
        const cand = eqCtx.spans[eqCtx.cursor];
        if (cand.start >= eqCtx.minOffset && !cand.display) {
          span = cand;
          eqCtx.cursor++;
          break;
        }
        if (cand.start < eqCtx.minOffset) {
          eqCtx.cursor++;
        } else {
          break;
        }
      }
    }
    const idx = tokens.length;
    tokens.push({ type: 'math', tex, rawMatch: m, span });
    return makeTok(idx);
  });

  // 3. Protect [^id] footnote references
  safe = safe.replace(/\[\^([^\]\n]+)\]/g, (m, fnId) => {
    const key = fnId.trim();
    if (eqCtx?.footnoteDefs && !eqCtx.footnoteDefs[key]) return m;
    let num = eqCtx?.fnNumMap?.[key];
    if (!num && eqCtx?.fnOrder) {
      num = eqCtx.fnOrder.length + 1;
      eqCtx.fnNumMap[key] = num;
      eqCtx.fnOrder.push({ key, num, text: eqCtx.footnoteDefs?.[key] || '' });
    }
    const idx = tokens.length;
    tokens.push({ type: 'footnote', key, num: num || key });
    return makeTok(idx);
  });

  // 4. Protect double-backtick ``code`` and single-backtick `code`
  safe = safe.replace(/``([^`\n]*(?:`[^`\n]+)*[^`\n]*)``|`([^`\n]+?)`/g, (_, gDouble, gSingle) => {
    const code = (gDouble !== undefined ? gDouble.trim() : gSingle) ?? '';
    const idx = tokens.length;
    tokens.push({ type: 'code', code });
    return makeTok(idx);
  });

  // 5. Protect autolinks (<https://...> / <email@domain>) and reference links [label][ref]
  safe = safe.replace(/<(https?:\/\/[^>\s]+)>/gi, (_, url) => {
    const idx = tokens.length;
    tokens.push({ type: 'link', label: url, href: url, title: '' });
    return makeTok(idx);
  });
  safe = safe.replace(/<([^\s@<>]+@[^\s@<>]+\.[^\s@<>]+)>/g, (_, email) => {
    const idx = tokens.length;
    tokens.push({ type: 'link', label: email, href: `mailto:${email}`, title: '' });
    return makeTok(idx);
  });
  safe = safe.replace(/\[([^\]\n]+)\]\[([^\]\n]*)\]/g, (full, label, refId) => {
    const key = (refId || label).trim().toLowerCase();
    const ref = eqCtx?.linkRefs?.[key];
    if (!ref) return full;
    const idx = tokens.length;
    tokens.push({ type: 'link', label, href: ref.url, title: ref.title || '' });
    return makeTok(idx);
  });
  safe = safe.replace(/\[([^\]\n]+)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)/g, (_, label, href, title) => {
    const idx = tokens.length;
    tokens.push({ type: 'link', label, href, title: title || '' });
    return makeTok(idx);
  });

  // Protect safe inline formatting tags (<u>, </u>, <span style="color:...">, </span>)
  safe = safe
    .replace(/<u>/gi, () => {
      const idx = tokens.length;
      tokens.push({ type: 'u-open' });
      return makeTok(idx);
    })
    .replace(/<\/u>/gi, () => {
      const idx = tokens.length;
      tokens.push({ type: 'u-close' });
      return makeTok(idx);
    })
    .replace(/<sub>/gi, () => {
      const idx = tokens.length;
      tokens.push({ type: 'sub-open' });
      return makeTok(idx);
    })
    .replace(/<\/sub>/gi, () => {
      const idx = tokens.length;
      tokens.push({ type: 'sub-close' });
      return makeTok(idx);
    })
    .replace(/<sup>/gi, () => {
      const idx = tokens.length;
      tokens.push({ type: 'sup-open' });
      return makeTok(idx);
    })
    .replace(/<\/sup>/gi, () => {
      const idx = tokens.length;
      tokens.push({ type: 'sup-close' });
      return makeTok(idx);
    })
    .replace(/<span\s+style=["']([^"']+)["']\s*>/gi, (_, rawStyle) => {
      const safeCss = parseSafeInlineSpanCss(rawStyle);
      const idx = tokens.length;
      tokens.push({ type: 'span-open', css: safeCss });
      return makeTok(idx);
    })
    .replace(/<\/span>/gi, () => {
      const idx = tokens.length;
      tokens.push({ type: 'span-close' });
      return makeTok(idx);
    });

  // Escape HTML, then apply bold/italic (* and _), strikethrough, and <br>
  let html = escapeHtml(safe)
    .replace(/&lt;br\s*\/?&gt;/gi, '<br>')
    .replace(/~~([^~\n]+?)~~/g, '<s>$1</s>')
    .replace(/\*\*\*([^*\n]+?)\*\*\*/g, '<strong><em>$1</em></strong>')
    .replace(/___([^_\n]+?)___/g, '<strong><em>$1</em></strong>')
    .replace(/\*\*_([^_\n]+?)_\*\*/g, '<strong><em>$1</em></strong>')
    .replace(/__\*([^*\n]+?)\*__/g, '<strong><em>$1</em></strong>')
    .replace(/\*\*([^*\n]+?)\*\*/g, '<strong>$1</strong>')
    .replace(/__([^_\n]+?)__/g, '<strong>$1</strong>')
    .replace(/(?<![\w])\*([^*\n]+?)\*(?![\w])/g, '<em>$1</em>')
    .replace(/(?<![\w])_([^_\n]+?)_(?![\w])/g, '<em>$1</em>');

  html = html.replace(/DOCXMDINLINE(\d+)END/g, (_, idxStr) => {
    const tok = tokens[Number(idxStr)];
    if (!tok) return '';
    if (tok.type === 'literal') return escapeHtml(tok.text);
    if (tok.type === 'code') return `<code>${escapeHtml(tok.code)}</code>`;
    if (tok.type === 'link') {
      const ttl = tok.title ? ` title="${escapeHtml(tok.title)}"` : '';
      return `<a href="${escapeHtml(tok.href)}"${ttl} target="_blank" rel="noopener">${escapeHtml(tok.label)}</a>`;
    }
    if (tok.type === 'u-open') return '<u>';
    if (tok.type === 'u-close') return '</u>';
    if (tok.type === 'sub-open') return '<sub>';
    if (tok.type === 'sub-close') return '</sub>';
    if (tok.type === 'sup-open') return '<sup>';
    if (tok.type === 'sup-close') return '</sup>';
    if (tok.type === 'span-open') return tok.css ? `<span style="${escapeHtml(tok.css)}">` : '<span>';
    if (tok.type === 'span-close') return '</span>';
    if (tok.type === 'footnote') {
      return `<a href="#word-fn-${escapeHtml(tok.key)}" class="word-fn-ref" contenteditable="false" data-fn-id="${escapeHtml(tok.key)}" title="Nota al pie ${escapeHtml(tok.num)}">[${escapeHtml(tok.num)}]</a>`;
    }
    const shouldDefer = Boolean(eqCtx?.deferKatex && eqCtx.renderedCount >= 40);
    if (eqCtx) eqCtx.renderedCount = (eqCtx.renderedCount || 0) + 1;
    const rendered = shouldDefer
      ? `<span class="word-math-pending" data-tex="${escapeHtml(tok.tex)}" data-display="0"><code>$${escapeHtml(tok.tex)}$</code></span>`
      : katexOk
      ? (() => {
          try {
            return window.katex.renderToString(tok.tex, {
              displayMode: false,
              throwOnError: false,
              strict: false,
            });
          } catch {
            return `<code>$${escapeHtml(tok.tex)}$</code>`;
          }
        })()
      : `<code>$${escapeHtml(tok.tex)}$</code>`;

    if (tok.span) {
      const activeCls =
        state.activeEqRange && state.activeEqRange.start === tok.span.start ? ' eq-active' : '';
      return `<span class="word-eq-editable${activeCls}" contenteditable="false" data-raw-latex="${escapeHtml(tok.rawMatch)}" data-eq-start="${tok.span.start}" data-eq-end="${tok.span.end}" data-eq-display="false" title="Clic para editar en el Editor de Ecuaciones">${rendered}</span>`;
    }
    return `<span class="word-eq-inline-protected" contenteditable="false" data-raw-latex="${escapeHtml(tok.rawMatch)}">${rendered}</span>`;
  });

  return html;
}

function parseStyleAttr(line) {
  let rest = String(line || '');
  let styleKey = null;
  let align = null;
  const suffixTokens = [];
  const attrRe = /\s+\{([^}]+)\}\s*$/;
  while (true) {
    const m = rest.match(attrRe);
    if (!m) break;
    const toks = m[1].trim().split(/\s+/);
    let consumed = false;
    const kept = [];
    for (const tok of toks) {
      if (/^\.align-(left|center|right|justify)$/i.test(tok)) {
        align = RegExp.$1.toLowerCase();
        kept.push(`.align-${align}`);
        consumed = true;
      } else if (tok.startsWith('.')) {
        const resolved = resolveCanonicalStyleKey(tok.slice(1), state.stylesRegistry);
        if (resolved) {
          styleKey = resolved;
          kept.push(tok);
          consumed = true;
        }
      }
    }
    if (!consumed) break;
    suffixTokens.unshift(...kept);
    rest = rest.slice(0, m.index).trimEnd();
  }
  const rawSuffix = suffixTokens.length ? ` {${suffixTokens.join(' ')}}` : '';
  return { text: rest, styleKey, align, rawSuffix };
}

function getStyleDisplayLabel(key) {
  const st = state.stylesRegistry.find((s) => s.key === key);
  return st?.wordName || STYLE_LABELS[key] || key;
}

function renderWordPreview(md) {
  const normalizedMd = (md || '').replace(/\r\n/g, '\n');
  const lines = normalizedMd.split('\n');
  const lineOffsets = computeLineOffsetsFast(normalizedMd);
  state.lineCount = lines.length;
  state.lineOffsets = lineOffsets;

  // Pre-scan footnote definitions, reference links [id]: url, TOC headings & defer KaTeX cleanly on large documents
  const footnoteDefs = {};
  const linkRefs = {};
  const tocHeadings = [];
  const outlineHeadings = [];
  const activeStyleCounts = {};
  const bumpActiveStyle = (k) => {
    const canon = resolveCanonicalStyleKey(k, state.stylesRegistry) || k || 'Normal';
    activeStyleCounts[canon] = (activeStyleCounts[canon] || 0) + 1;
  };
  let hasSectionBreaksPre = false;
  let inPreFence = false;
  for (let k = 0; k < lines.length; k++) {
    const tr = lines[k].trim();
    if (/^(```|~~~)/.test(tr)) {
      inPreFence = !inPreFence;
      continue;
    }
    if (inPreFence) continue;
    if (/^\*{3,}\s*$/.test(tr)) {
      hasSectionBreaksPre = true;
      continue;
    }
    const fnM = tr.match(/^\[\^([^\]]+)\]:\s*(.+)$/);
    if (fnM) {
      footnoteDefs[fnM[1].trim()] = fnM[2].trim();
      continue;
    }
    const refM = tr.match(/^\[([^\]]+)\]:\s+(\S+)(?:\s+"([^"]*)")?\s*$/);
    if (refM) {
      linkRefs[refM[1].trim().toLowerCase()] = { url: refM[2].replace(/^<|>$/g, ''), title: refM[3] || '' };
      continue;
    }
    const hmPre = tr.match(/^(#{1,4})\s+(.+)$/);
    if (hmPre) {
      const parsed = parseStyleAttr(hmPre[2]);
      const isDocTitle = parsed.styleKey === 'Titulo';
      outlineHeadings.push({
        line: k,
        pos: lineOffsets[k] ?? 0,
        lvl: isDocTitle ? 0 : hmPre[1].length,
        text: parsed.text,
      });
      if (!isDocTitle && hmPre[1].length <= 3) {
        tocHeadings.push({ line: k, level: hmPre[1].length, text: parsed.text });
      }
    }
  }

  const eqCtx = {
    spans: lines.length <= 4500 ? findAllMathSpans(normalizedMd) : [],
    cursor: 0,
    minOffset: 0,
    deferKatex: lines.length >= 1200,
    renderedCount: 0,
    footnoteDefs,
    linkRefs,
    fnNumMap: {},
    fnOrder: [],
  };

  const blocksOut = [];
  const commentsCollected = [];
  let currentSectionCols = 0; // 0 = inherit document global columns; 1|2|3 = explicit section override
  let sectionItems = hasSectionBreaksPre ? [] : null;
  let sectionStartLine = 0;
  let wordSectionIdx = 0;

  let i = 0;
  let numCounters = [0, 0, 0, 0];
  let inNumberedRun = false;
  let styleCount = 0;
  let mathCount = 0;
  let collapsedBelowLevel = null;

  const flushSectionIfOpen = (endLine) => {
    if (hasSectionBreaksPre && sectionItems) {
      const sl = getSectionLayout(wordSectionIdx);
      const secCols = Number(sl?.columns) || 1;
      const isAct = wordSectionIdx === state.activeSectionIdx;
      const inner = sectionItems.map((it) => it.html).join('\n');
      const secHtml = `<div class="word-block word-section-frame${isAct ? ' active-section' : ''}" data-section-idx="${wordSectionIdx}" data-section-cols="${secCols}" data-block-start="${sectionStartLine}" data-block-end="${endLine}">${inner}</div>`;
      blocksOut.push({
        startLine: sectionStartLine,
        endLine,
        hash: fnv1aHash(`${secHtml}|${secCols}|${isAct ? 1 : 0}`),
        html: secHtml,
      });
      sectionItems = [];
      return;
    }
    if (sectionItems && sectionItems.length > 0 && currentSectionCols > 0) {
      const inner = sectionItems.map((it) => it.html).join('\n');
      const secHtml = `<div class="word-block word-section-cols" data-section-cols="${currentSectionCols}" data-block-start="${sectionStartLine}" data-block-end="${endLine}">${inner}</div>`;
      blocksOut.push({
        startLine: sectionStartLine,
        endLine,
        hash: fnv1aHash(secHtml),
        html: secHtml,
      });
    }
    sectionItems = currentSectionCols > 0 ? [] : null;
  };

  const injectCommentsAndHash = (blockHtml, blockStartLine, blockEndLine, pendingComments) => {
    let finalHtml = blockHtml;
    if (pendingComments && pendingComments.length > 0) {
      const chips = pendingComments
        .map((cm) => {
          const cIdx = commentsCollected.length;
          commentsCollected.push({ ...cm, line: blockStartLine, idx: cIdx });
          return `<span class="word-comment-chip" contenteditable="false" data-comment-idx="${cIdx}" title="${escapeHtml(cm.author)}: ${escapeHtml(cm.text)}">💬 ${escapeHtml(cm.author)}</span>`;
        })
        .join('');
      finalHtml = finalHtml.replace(/(<\/(?:p|div|blockquote|pre|h[1-6])>)$/, `${chips}$1`);
    }
    const rawSlice = lines.slice(blockStartLine, Math.min(lines.length, blockEndLine + 1)).join('\n');
    const hash = fnv1aHash(
      `${rawSlice}|${finalHtml.includes('word-section-hidden') ? 1 : 0}|${finalHtml.includes('eq-active') ? 1 : 0}|${pendingComments?.length || 0}`
    );
    finalHtml = finalHtml.replace('<div class="word-block', `<div data-bh="${hash}" class="word-block`)
      .replace('<p class="word-block', `<p data-bh="${hash}" class="word-block`)
      .replace('<blockquote class="word-block', `<blockquote data-bh="${hash}" class="word-block`)
      .replace('<hr class="word-block', `<hr data-bh="${hash}" class="word-block`)
      .replace('<pre class="word-block', `<pre data-bh="${hash}" class="word-block`);
    return { startLine: blockStartLine, endLine: blockEndLine, hash, html: finalHtml };
  };

  let pendingCommentsRef = null;
  const pushBlockHtml = (blockHtml, headingLvl = null, customStart = null, customEnd = null) => {
    const bStart = customStart ?? blockStartLineRef;
    const bEnd = customEnd ?? bStart;
    let outHtml = blockHtml;
    if (headingLvl !== null) {
      if (collapsedBelowLevel !== null && headingLvl <= collapsedBelowLevel) {
        collapsedBelowLevel = null;
      }
      if (collapsedBelowLevel === null && state.collapsedHeadings.has(Number(headingLvlLineRef))) {
        collapsedBelowLevel = headingLvl;
      }
    } else if (collapsedBelowLevel !== null) {
      outHtml = outHtml.replace('class="word-block', 'class="word-block word-section-hidden');
    }
    const entry = injectCommentsAndHash(outHtml, bStart, bEnd, pendingCommentsRef);
    pendingCommentsRef = null;
    if (sectionItems) {
      sectionItems.push(entry);
    } else {
      blocksOut.push(entry);
    }
  };
  let blockStartLineRef = 0;
  let headingLvlLineRef = -1;
  const headingCounters = [0, 0, 0, 0];

  const badgeHtml = (key) => {
    bumpActiveStyle(key);
    const label = getStyleDisplayLabel(key);
    return `<span class="style-tag-badge" contenteditable="false">${escapeHtml(label)}</span>`;
  };
  const dragHandleHtml = `<span class="word-drag-handle" draggable="true" contenteditable="false" title="Clic para seleccionar bloque/párrafo · Arrastra para reordenar">⋮⋮</span>`;

  while (i < lines.length) {
    const raw = lines[i];
    const trimmed = raw.trim();
    if (!trimmed) {
      // Preserve intentional blank paragraphs created by pressing Enter (double blank)
      if (i > 0 && i + 1 < lines.length && lines[i + 1].trim() === '') {
        i++;
        const emptyIdx = i;
        blockStartLineRef = emptyIdx;
        pushBlockHtml(
          `<p class="word-block ws-Normal word-empty-para" data-block-start="${emptyIdx}" data-block-end="${emptyIdx}">${dragHandleHtml}${badgeHtml('Normal')}<span class="word-editable-text" data-block-kind="paragraph" data-line-start="${emptyIdx}" data-line-end="${emptyIdx}" data-md-prefix="" data-md-suffix=""></span></p>`,
          null,
          emptyIdx,
          emptyIdx
        );
        i++;
        continue;
      }
      i++;
      continue;
    }

    // Hidden CSS export block <!-- hidden: ... --> (never rendered visually in Word/HTML/PDF)
    if (/^<!--\s*hidden\b/i.test(trimmed)) {
      while (i < lines.length && !/-->/.test(lines[i])) i++;
      if (i < lines.length) i++;
      continue;
    }

    // Footnote or reference link definition line (not rendered inline)
    if (/^\[\^([^\]]+)\]:\s*(.+)$/.test(trimmed) || /^\[([^\]]+)\]:\s+\S+(?:\s+"[^"]*")?\s*$/.test(trimmed)) {
      i++;
      continue;
    }

    // Explicit page break: ___ (new standard) or legacy <!-- pagebreak --> / \newpage
    if (/^(?:_{3,}|<!--\s*pagebreak\s*-->|---pagebreak---|\\newpage)$/i.test(trimmed)) {
      blockStartLineRef = i;
      pushBlockHtml(
        `<div class="word-block word-page-break" contenteditable="false" data-block-kind="raw" data-raw-md="${escapeHtml(raw)}" data-block-start="${i}" data-block-end="${i}">Salto de página (___)</div>`,
        null,
        i,
        i
      );
      i++;
      continue;
    }

    // Explicit Word Section Break: *** (allows changing section layout in Word view; layout metadata is not stored in MD)
    if (/^\*{3,}\s*$/.test(trimmed)) {
      flushSectionIfOpen(i - 1);
      wordSectionIdx += 1;
      sectionStartLine = i + 1;
      const nextSl = getSectionLayout(wordSectionIdx);
      const secDesc = `${nextSl.size || 'A4'} · ${nextSl.orientation === 'landscape' ? 'Horiz.' : 'Vert.'} · ${nextSl.columns || 1} col`;
      const sbHtml = `<div class="word-block word-section-break" contenteditable="false" data-target-section="${wordSectionIdx}" data-block-kind="raw" data-raw-md="${escapeHtml(raw)}" data-block-start="${i}" data-block-end="${i}"><span class="word-section-break-pill">Salto de sección ${wordSectionIdx + 1} (${escapeHtml(secDesc)})</span></div>`;
      blocksOut.push({
        startLine: i,
        endLine: i,
        hash: fnv1aHash(sbHtml),
        html: sbHtml,
      });
      i++;
      continue;
    }

    // Explicit section columns directive <!-- columns: 1|2|3 -->
    const secColsM = trimmed.match(/^<!--\s*columns:\s*([123])\s*-->$/i);
    if (secColsM) {
      flushSectionIfOpen(i - 1);
      const nextC = Number(secColsM[1]);
      currentSectionCols = nextC;
      sectionStartLine = i + 1;
      sectionItems = nextC > 0 ? [] : null;
      blocksOut.push({
        startLine: i,
        endLine: i,
        hash: fnv1aHash(`sec:${i}:${nextC}`),
        html: `<div class="word-block word-section-banner" contenteditable="false" data-block-kind="raw" data-raw-md="${escapeHtml(raw)}" data-block-start="${i}" data-block-end="${i}">Sección: ${nextC} columna${nextC > 1 ? 's' : ''}</div>`,
      });
      i++;
      continue;
    }

    // Explicit [TOC] automatic Table of Contents
    if (/^\[TOC\]$/i.test(trimmed)) {
      blockStartLineRef = i;
      const tocRows = tocHeadings.length
        ? tocHeadings
            .map(
              (h) =>
                `<a href="#word-h-${h.line}" class="word-toc-item" data-jump-line="${h.line}" style="padding-left:${(h.level - 1) * 16}px"><span>${escapeHtml(h.text)}</span><span class="muted-text">Línea ${h.line + 1}</span></a>`
            )
            .join('')
        : '<div class="muted-text">Sin títulos (# Título 1..3) para mostrar en la tabla de contenidos.</div>';
      pushBlockHtml(
        `<div class="word-block word-toc-box" contenteditable="false" data-block-kind="raw" data-raw-md="[TOC]" data-block-start="${i}" data-block-end="${i}"><div class="word-toc-title">Tabla de Contenidos</div><div class="word-toc-list">${tocRows}</div></div>`,
        null,
        i,
        i
      );
      i++;
      continue;
    }

    // Fenced code block ```lang
    const fenceM = trimmed.match(/^```([A-Za-z0-9_-]*)\s*$/);
    if (fenceM) {
      inNumberedRun = false;
      const bStart = i;
      const lang = fenceM[1] || '';
      const codeLines = [];
      i++;
      while (i < lines.length && !/^```\s*$/.test(lines[i].trim())) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      const bEnd = i - 1;
      const rawCode = lines.slice(bStart, bEnd + 1).join('\n');
      blockStartLineRef = bStart;
      const langBadge = lang ? `<div class="word-code-lang">${escapeHtml(lang)}</div>` : '';
      pushBlockHtml(
        `<div class="word-block word-code-block" contenteditable="false" draggable="true" data-block-kind="raw" data-raw-md="${escapeHtml(rawCode)}" data-block-start="${bStart}" data-block-end="${bEnd}">${dragHandleHtml}${langBadge}<pre style="margin:0;white-space:pre-wrap;font:inherit">${escapeHtml(codeLines.join('\n'))}</pre></div>`,
        null,
        bStart,
        bEnd
      );
      continue;
    }

    const blockStartLine = i;
    blockStartLineRef = blockStartLine;
    let pendingOverride = null;
    let pendingTableLayout = null;
    const localComments = [];
    for (let dirPass = 0; dirPass < 4 && i < lines.length; dirPass++) {
      const curDir = lines[i].trim();
      const cm = curDir.match(/^<!--\s*style:\s*(.+?)\s*-->$/i);
      const tl = curDir.match(/^<!--\s*table-layout:\s*(\{.*\})\s*-->$/i);
      const noteM = curDir.match(/^<!--\s*comment:\s*(.+?)\s*-->$/i);
      if (cm) {
        pendingOverride = resolveCanonicalStyleKey(cm[1], state.stylesRegistry);
        i++;
      } else if (tl) {
        try {
          pendingTableLayout = JSON.parse(tl[1]);
        } catch {}
        i++;
      } else if (noteM) {
        const parts = noteM[1].split('|').map((s) => s.trim());
        localComments.push(
          parts.length >= 3
            ? { author: parts[0], date: parts[1], text: parts.slice(2).join(' | '), commentLine: i }
            : { author: 'Revisor', date: new Date().toISOString().slice(0, 10), text: noteM[1], commentLine: i }
        );
        i++;
      } else {
        break;
      }
    }
    pendingCommentsRef = localComments.length ? localComments : null;
    if (i >= lines.length) break;

    const lineStartOff = lineOffsets[i] ?? 0;
    eqCtx.minOffset = lineStartOff;
    const line = lines[i];
    const lt = line.trim();

    // Display math $$...$$
    if (lt.startsWith('$$')) {
      inNumberedRun = false;
      let tex = '';
      if (lt.length > 4 && lt.endsWith('$$')) {
        tex = lt.slice(2, -2).trim();
        i++;
      } else {
        const arr = [];
        const first = lt.slice(2).trim();
        if (first) arr.push(first);
        i++;
        while (i < lines.length) {
          const cur = lines[i];
          const endIdx = cur.indexOf('$$');
          if (endIdx !== -1) {
            const before = cur.slice(0, endIdx).trim();
            if (before) arr.push(before);
            i++;
            break;
          }
          arr.push(cur);
          i++;
        }
        tex = arr.join('\n').trim();
      }
      const blockEndLine = i - 1;
      mathCount++;
      let dispSpan = null;
      while (eqCtx.cursor < eqCtx.spans.length) {
        const cand = eqCtx.spans[eqCtx.cursor];
        if (cand.start >= lineStartOff && cand.display) {
          dispSpan = cand;
          eqCtx.cursor++;
          break;
        }
        if (cand.start < lineStartOff) eqCtx.cursor++;
        else break;
      }

      let rendered = eqCtx.deferKatex && eqCtx.renderedCount >= 40
        ? `<span class="word-math-pending" data-tex="${escapeHtml(tex)}" data-display="1"><code>$$${escapeHtml(tex)}$$</code></span>`
        : `<code>${escapeHtml(tex)}</code>`;
      if (!(eqCtx.deferKatex && eqCtx.renderedCount >= 40) && typeof window.katex !== 'undefined') {
        try {
          rendered = window.katex.renderToString(tex, { displayMode: true, throwOnError: false, strict: false });
        } catch {}
      }
      eqCtx.renderedCount += 1;
      const rawBlockMd = lines.slice(blockStartLine, blockEndLine + 1).join('\n');
      if (dispSpan) {
        const activeCls =
          state.activeEqRange && state.activeEqRange.start === dispSpan.start ? ' eq-active' : '';
        pushBlockHtml(
          `<div class="word-block word-math-block word-eq-editable${activeCls}" contenteditable="false" draggable="true" data-block-kind="raw" data-raw-md="${escapeHtml(rawBlockMd)}" data-block-start="${blockStartLine}" data-block-end="${blockEndLine}" data-eq-start="${dispSpan.start}" data-eq-end="${dispSpan.end}" data-eq-display="true" title="Clic para editar · Arrastra para mover">${dragHandleHtml}${rendered}</div>`,
          null,
          blockStartLine,
          blockEndLine
        );
      } else {
        const approxStart = lineOffsets[blockStartLine] ?? 0;
        const approxEnd = (lineOffsets[blockEndLine] ?? approxStart) + (lines[blockEndLine]?.length || 0);
        pushBlockHtml(
          `<div class="word-block word-math-block word-eq-editable" contenteditable="false" draggable="true" data-block-kind="raw" data-raw-md="${escapeHtml(rawBlockMd)}" data-block-start="${blockStartLine}" data-block-end="${blockEndLine}" data-eq-start="${approxStart}" data-eq-end="${approxEnd}" data-eq-display="true" title="Clic para editar · Arrastra para mover">${dragHandleHtml}${rendered}</div>`,
          null,
          blockStartLine,
          blockEndLine
        );
      }
      continue;
    }

    // Inline SVG block (resizable with grip)
    if (/^<svg\b/i.test(lt)) {
      inNumberedRun = false;
      const svgLines = [line];
      while (!/<\/svg>/i.test(svgLines[svgLines.length - 1]) && i + 1 < lines.length) {
        i++;
        svgLines.push(lines[i]);
      }
      const blockEndLine = i;
      const rawBlockMd = lines.slice(blockStartLine, blockEndLine + 1).join('\n');
      i++;
      styleCount++;
      pushBlockHtml(
        `<div class="word-block ws-Imagen" contenteditable="false" draggable="true" data-block-kind="raw" data-raw-md="${escapeHtml(rawBlockMd)}" data-block-start="${blockStartLine}" data-block-end="${blockEndLine}">${dragHandleHtml}${badgeHtml('Imagen')}<div class="word-img-box" data-img-line="${blockEndLine}" data-img-kind="svg">${svgLines.join('\n')}<span class="word-img-grip" contenteditable="false" title="Arrastra para redimensionar"></span></div></div>`,
        null,
        blockStartLine,
        blockEndLine
      );
      continue;
    }

    // Horizontal rule ---
    if (/^-{3,}\s*$/.test(lt)) {
      inNumberedRun = false;
      pushBlockHtml(
        `<hr class="word-block ws-Hr" contenteditable="false" data-block-kind="raw" data-raw-md="${escapeHtml(line)}" data-block-start="${blockStartLine}" data-block-end="${i}" />`
      );
      i++;
      continue;
    }

    // 4-space or tab indented code block (when not a list item)
    if (/^(?: {4}|\t)\S/.test(line) && !/^\s*(?:[-*+]|\d+[.)])\s/.test(line)) {
      inNumberedRun = false;
      const cStart = i;
      const codeLines = [];
      while (i < lines.length && (/^(?: {4}|\t)/.test(lines[i]) || lines[i].trim() === '')) {
        if (lines[i].trim() === '' && (i + 1 >= lines.length || !/^(?: {4}|\t)/.test(lines[i + 1]))) break;
        codeLines.push(lines[i].replace(/^(?: {4}|\t)/, ''));
        i++;
      }
      const cEnd = i - 1;
      const rawCode = lines.slice(blockStartLine, cEnd + 1).join('\n');
      pushBlockHtml(
        `<div class="word-block word-code-block" contenteditable="false" draggable="true" data-block-kind="raw" data-raw-md="${escapeHtml(rawCode)}" data-block-start="${blockStartLine}" data-block-end="${cEnd}">${dragHandleHtml}<pre style="margin:0;white-space:pre-wrap;font:inherit">${escapeHtml(codeLines.join('\n').trimEnd())}</pre></div>`,
        null,
        blockStartLine,
        cEnd
      );
      continue;
    }

    // Blockquote > ... (supports nested >> and consecutive lines)
    if (/^>\s?/.test(lt)) {
      inNumberedRun = false;
      const qStart = i;
      let maxDepth = 1;
      const qLines = [];
      while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
        const qMatch = lines[i].trim().match(/^((?:>\s?)+)(.*)$/);
        const depth = Math.min(3, (qMatch?.[1]?.match(/>/g) || ['>']).length);
        if (depth > maxDepth) maxDepth = depth;
        qLines.push(qMatch ? qMatch[2] : lines[i].trim().replace(/^>\s?/, ''));
        i++;
      }
      const qEnd = i - 1;
      const { text: qText, align, rawSuffix } = parseStyleAttr(qLines.join(' '));
      const depthCls = maxDepth > 1 ? ` quote-depth-${maxDepth}` : '';
      const alignStyle = align ? ` style="text-align:${align}"` : '';
      pushBlockHtml(
        `<blockquote class="word-block ws-Quote${depthCls}" data-block-start="${blockStartLine}" data-block-end="${qEnd}"${alignStyle}>${dragHandleHtml}<span class="word-editable-text" data-block-kind="quote" data-line-start="${qStart}" data-line-end="${qEnd}" data-md-prefix="${escapeHtml('> '.repeat(maxDepth))}" data-md-suffix="${escapeHtml(rawSuffix)}">${renderInlineMarkdownWithKatex(qText, eqCtx)}</span></blockquote>`,
        null,
        blockStartLine,
        qEnd
      );
      continue;
    }

    // Linked image [![alt](src)](href) or Standalone Image ![alt|width?](src "title"?) {.Imagen?}
    const linkedImgM = lt.match(/^\[!\[([^\]]*)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)\]\(([^)\s]+)(?:\s+"[^"]*")?\)(?:\s+\{([^}]+)\})?$/);
    const imgM = !linkedImgM && lt.match(/^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)(?:\s+\{([^}]+)\})?$/);
    if (linkedImgM || imgM) {
      inNumberedRun = false;
      const rawAlt = (linkedImgM ? linkedImgM[1] : imgM[1]) || 'Imagen';
      const altWidthM = rawAlt.match(/^(.*?)\|(\d+)(?:x\d+)?$/);
      const alt = (altWidthM ? altWidthM[1] : rawAlt) || 'Imagen';
      const imgWidth = altWidthM ? Number(altWidthM[2]) : 0;
      const src = (linkedImgM ? linkedImgM[2] : imgM[2]).trim();
      const imgTitle = (linkedImgM ? linkedImgM[3] : imgM[3]) || '';
      const rawAttrs = linkedImgM ? linkedImgM[5] : imgM[4];
      const parsedAttr = rawAttrs ? parseStyleAttr(`x {${rawAttrs}}`) : { styleKey: null, align: null };
      const sKey = parsedAttr.styleKey || pendingOverride || 'Imagen';
      const alignStyle = parsedAttr.align ? ` style="text-align:${parsedAttr.align}"` : '';
      const resolvedSrc = state.mediaStore[src]?.dataUrl || src;
      const blockEndLine = i;
      const rawBlockMd = lines.slice(blockStartLine, blockEndLine + 1).join('\n');
      const widthStyle = imgWidth > 0 ? ` style="width:${imgWidth}px"` : '';
      const titleAttr = imgTitle ? ` title="${escapeHtml(imgTitle)}"` : '';
      styleCount++;
      const innerImg = `<img src="${escapeHtml(resolvedSrc)}" alt="${escapeHtml(alt)}"${titleAttr}${widthStyle} />`;
      const wrappedImg = linkedImgM
        ? `<a href="${escapeHtml(linkedImgM[4])}" target="_blank" rel="noopener">${innerImg}</a>`
        : innerImg;
      pushBlockHtml(
        `<div class="word-block ws-${sKey}" contenteditable="false" draggable="true" data-block-kind="raw" data-raw-md="${escapeHtml(rawBlockMd)}" data-block-start="${blockStartLine}" data-block-end="${blockEndLine}"${alignStyle}>${dragHandleHtml}${badgeHtml(sKey)}<div class="word-img-box" data-img-line="${i}" data-img-kind="img">${wrappedImg}<span class="word-img-grip" contenteditable="false" title="Arrastra para redimensionar (doble clic: tamaño original)"></span></div></div>`,
        null,
        blockStartLine,
        blockEndLine
      );
      i++;
      continue;
    }

    // Markdown Table (editable cells + column alignment + row/col/table selectors)
    if (
      lt.startsWith('|') &&
      i + 1 < lines.length &&
      /^\s*\|?[\s:|-]+\|[\s:|-]*$/.test(lines[i + 1])
    ) {
      inNumberedRun = false;
      const tStartLine = i;
      const tLines = [lt];
      const sepLineRaw = lines[i + 1].trim();
      i += 2;
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        tLines.push(lines[i].trim());
        i++;
      }
      const tEndLine = i - 1;
      const parseRow = (s) =>
        s
          .replace(/^\|/, '')
          .replace(/\|$/, '')
          .split(/(?<!\\)\|/)
          .map((c) => c.replace(/\\\|/g, '|').trim());

      const rows = tLines.map(parseRow);
      const colCount = rows[0].length;
      const aligns = parseRow(sepLineRaw).map((cell) => {
        const l = cell.startsWith(':');
        const r = cell.endsWith(':');
        if (l && r) return 'center';
        if (r) return 'right';
        return 'left';
      });
      const tFit = ['window', 'content', 'fixed'].includes(pendingTableLayout?.fit) ? pendingTableLayout.fit : 'window';
      const tCols =
        Array.isArray(pendingTableLayout?.cols) && pendingTableLayout.cols.length === colCount
          ? pendingTableLayout.cols.map((w) => Math.max(44, Math.round(Number(w) || 120)))
          : null;
      const layoutAttrObj = { fit: tFit, cols: tCols, spans: pendingTableLayout?.spans || null };
      if (Array.isArray(pendingTableLayout?.vSpans) && pendingTableLayout.vSpans.length) {
        layoutAttrObj.vSpans = pendingTableLayout.vSpans;
      }
      if (pendingTableLayout?.cellBg && typeof pendingTableLayout.cellBg === 'object' && Object.keys(pendingTableLayout.cellBg).length) {
        layoutAttrObj.cellBg = pendingTableLayout.cellBg;
      }
      const layoutAttr = escapeHtml(JSON.stringify(layoutAttrObj));
      const fixedTblW = tFit === 'fixed' && tCols ? 24 + tCols.reduce((a, b) => a + b, 0) : 0;
      const tblStyleAttr = fixedTblW > 0 ? ` style="width:${fixedTblW}px"` : '';
      const colGroupHtml =
        tFit === 'fixed' && tCols
          ? `<colgroup><col style="width:24px" />${tCols.map((w) => `<col style="width:${w}px" />`).join('')}</colgroup>`
          : '';
      const colBarHtml =
        `<tr class="wt-col-bar" contenteditable="false">` +
          `<th class="wt-corner-sel" contenteditable="false" data-wt-sel="table" title="Clic para seleccionar toda la tabla">⊞</th>` +
          rows[0].map((_, cIdx) => `<th class="wt-col-handle" contenteditable="false" data-wt-sel="col" data-col="${cIdx}" title="Clic para seleccionar columna ${cIdx + 1} · Clic derecho para alinear">▾<span class="wt-col-resizer" data-wt-resize-col="${cIdx}" title="Arrastrar para cambiar ancho de columna ${cIdx + 1}"></span></th>`).join('') +
        `</tr>`;
      const spanMap = new Map();
      if (Array.isArray(pendingTableLayout?.spans)) {
        for (const sp of pendingTableLayout.spans) {
          if (Array.isArray(sp) && sp.length >= 3) spanMap.set(`${sp[0]}:${sp[1]}`, Math.max(1, Number(sp[2]) || 1));
        }
      }
      const vSpanMap = new Map();
      const vCoveredCells = new Set();
      if (Array.isArray(pendingTableLayout?.vSpans)) {
        for (const vp of pendingTableLayout.vSpans) {
          if (Array.isArray(vp) && vp.length >= 3) {
            const sr = Math.max(1, Number(vp[0]) || 1); // body rows (>= 1)
            const sc = Math.max(0, Number(vp[1]) || 0);
            const rSpan = Math.max(2, Number(vp[2]) || 2);
            const hSpan = spanMap.get(`${sr}:${sc}`) || 1;
            vSpanMap.set(`${sr}:${sc}`, rSpan);
            for (let rr = sr + 1; rr < Math.min(rows.length, sr + rSpan); rr++) {
              for (let cc = sc; cc < sc + hSpan; cc++) vCoveredCells.add(`${rr}:${cc}`);
            }
          }
        }
      }
      const cellBgMap = pendingTableLayout?.cellBg && typeof pendingTableLayout.cellBg === 'object' ? pendingTableLayout.cellBg : {};
      const cellStyleAttr = (rNum, cNum) => {
        const al = aligns[cNum] || 'left';
        const bg = cellBgMap[`${rNum}:${cNum}`];
        const bgCss = bg && /^#[0-9A-Fa-f]{6}$/.test(bg) ? `;background-color:${bg}` : '';
        return ` style="text-align:${al}${bgCss}"`;
      };
      const headCellsHtml = [];
      for (let cIdx = 0; cIdx < rows[0].length; cIdx++) {
        const spanVal = spanMap.get(`0:${cIdx}`) || 1;
        const csAttr = spanVal > 1 ? ` colspan="${spanVal}"` : '';
        headCellsHtml.push(
          `<th contenteditable="true" data-r="0" data-c="${cIdx}"${csAttr}${cellStyleAttr(0, cIdx)}>${renderInlineMarkdownWithKatex(rows[0][cIdx], eqCtx)}</th>`
        );
        if (spanVal > 1) cIdx += spanVal - 1;
      }
      const headHtml =
        `<th class="wt-row-handle" contenteditable="false" data-wt-sel="row" data-row="0" title="Clic para seleccionar fila de cabecera">▸</th>` +
        headCellsHtml.join('');
      const bodyHtml = rows
        .slice(1)
        .map((r, rIdx) => {
          const rowNum = rIdx + 1;
          const cells = [];
          for (let cIdx = 0; cIdx < colCount; cIdx++) {
            const spanVal = spanMap.get(`${rowNum}:${cIdx}`) || 1;
            if (vCoveredCells.has(`${rowNum}:${cIdx}`)) {
              if (spanVal > 1) cIdx += spanVal - 1;
              continue;
            }
            const vSpanVal = vSpanMap.get(`${rowNum}:${cIdx}`) || 1;
            const csAttr = spanVal > 1 ? ` colspan="${spanVal}"` : '';
            const rsAttr = vSpanVal > 1 ? ` rowspan="${vSpanVal}"` : '';
            cells.push(`<td contenteditable="true" data-r="${rowNum}" data-c="${cIdx}"${csAttr}${rsAttr}${cellStyleAttr(rowNum, cIdx)}>${renderInlineMarkdownWithKatex(r[cIdx] ?? '', eqCtx)}</td>`);
            if (spanVal > 1) cIdx += spanVal - 1;
          }
          return `<tr><td class="wt-row-handle" contenteditable="false" data-wt-sel="row" data-row="${rowNum}" title="Clic para seleccionar fila ${rowNum + 1}">▸</td>${cells.join('')}</tr>`;
        })
        .join('');
      styleCount++;
      pushBlockHtml(
        `<div class="word-block word-table-wrap" contenteditable="false" data-block-start="${blockStartLine}" data-block-end="${tEndLine}" data-line-start="${tStartLine}" data-line-end="${tEndLine}" data-block-kind="table" data-table-layout="${layoutAttr}">` +
          `${dragHandleHtml}` +
          `<div class="word-table-bar" contenteditable="false">` +
            `${badgeHtml(pendingOverride || 'Tabla')}` +
            `<div class="word-table-actions">` +
              `<button type="button" class="wt-btn${tFit === 'window' ? ' active' : ''}" data-wt-fit="window" title="Ajustar al ancho de la ventana">↔ Ventana</button>` +
              `<button type="button" class="wt-btn${tFit === 'content' ? ' active' : ''}" data-wt-fit="content" title="Ajustar al contenido">⊟ Contenido</button>` +
              `<button type="button" class="wt-btn${tFit === 'fixed' ? ' active' : ''}" data-wt-fit="fixed" title="Ancho libre por columna (arrastra bordes)">⇥ Ancho libre</button>` +
              `<button type="button" class="wt-btn" data-wt-action="add-row" title="Añadir fila">+ Fila</button>` +
              `<button type="button" class="wt-btn" data-wt-action="add-col" title="Añadir columna">+ Col</button>` +
            `</div>` +
          `</div>` +
          `<table class="word-table wt-fit-${tFit}"${tblStyleAttr}>${colGroupHtml}<thead>${colBarHtml}<tr>${headHtml}</tr></thead><tbody>${bodyHtml}</tbody></table>` +
        `</div>`,
        null,
        blockStartLine,
        tEndLine
      );
      continue;
    }

    // Setext Heading (text followed by === for H1 or --- for H2)
    if (i + 1 < lines.length && /^(?:={2,}|-{2,})\s*$/.test(lines[i + 1].trim()) && !lt.startsWith('#') && !lt.startsWith('|')) {
      inNumberedRun = false;
      const hLine = i;
      const lvl = lines[i + 1].trim().startsWith('=') ? 1 : 2;
      const { text, styleKey, align, rawSuffix } = parseStyleAttr(lt);
      const sKey = styleKey || pendingOverride || `Titulo${lvl}`;
      const alignStyle = align ? ` style="text-align:${align}"` : '';
      styleCount++;
      headingLvlLineRef = hLine;
      pushBlockHtml(
        `<div class="word-block ws-${sKey}" data-block-start="${blockStartLine}" data-block-end="${hLine + 1}"${alignStyle}>${dragHandleHtml}${badgeHtml(sKey)}<span class="word-editable-text" data-block-kind="heading" data-line-start="${hLine}" data-line-end="${hLine}" data-md-prefix="${'#'.repeat(lvl)} " data-md-suffix="${escapeHtml(rawSuffix)}">${renderInlineMarkdownWithKatex(text, eqCtx)}</span></div>`,
        lvl,
        blockStartLine,
        hLine + 1
      );
      i += 2;
      continue;
    }

    // Heading (# .. ######, collapsible section toggle for Titulo1..4 & numbered headings)
    const hm = lt.match(/^(#{1,6})\s+(.+)$/);
    if (hm) {
      inNumberedRun = false;
      const hLine = i;
      const lvl = hm[1].length;
      const { text, styleKey, align, rawSuffix } = parseStyleAttr(hm[2]);
      const alignStyle = align ? ` style="text-align:${align}"` : '';
      const numParsed = lvl <= 4 ? parseNumberedHeadingPrefix(text) : null;
      const canUpgradeToNum = Boolean(numParsed) && (!styleKey || /^Titulo[1-4]$/.test(styleKey));
      const sKey = canUpgradeToNum
        ? `Titulo${lvl}-Num`
        : styleKey || pendingOverride || `Titulo${lvl}`;
      const stDef = state.stylesRegistry.find((s) => s.key === sKey);
      const isNumHeading = sKey.endsWith('-Num') || Boolean(stDef?.numberedHeading);

      let mdPrefix = `${hm[1]} `;
      let headingNumHtml = '';
      let displayBody = text;

      if (isNumHeading) {
        if (numParsed) {
          for (let k = 0; k < Math.min(4, numParsed.segments.length); k++) {
            headingCounters[k] = numParsed.segments[k];
          }
          for (let k = numParsed.segments.length; k < 4; k++) headingCounters[k] = 0;
        } else {
          for (let k = 0; k < lvl - 1; k++) {
            if (headingCounters[k] === 0) headingCounters[k] = 1;
          }
          headingCounters[lvl - 1] += 1;
          for (let k = lvl; k < 4; k++) headingCounters[k] = 0;
        }
        const numLabel = numParsed
          ? `${numParsed.numStr}${numParsed.hasTrailingDot ? '.' : ''}`
          : `${headingCounters.slice(0, lvl).join('.')}.`;
        mdPrefix = `${hm[1]} ${numLabel} `;
        headingNumHtml = `<span class="ws-heading-num" contenteditable="false">${escapeHtml(numLabel)}</span>`;
        displayBody = numParsed ? numParsed.rest : text;
      }

      const isDocTitle = sKey === 'Titulo';
      const isCollapsed = state.collapsedHeadings.has(hLine);
      const collapseBtn = !isDocTitle
        ? `<button type="button" class="ws-collapse-btn" contenteditable="false" data-collapse-line="${hLine}" title="Contraer o expandir sección">${isCollapsed ? '▸' : '▾'}</button>`
        : '';
      mathCount += (displayBody.match(/(?<!\\)\$[^\n$]+\$/g) || []).length;
      styleCount++;
      headingLvlLineRef = hLine;
      pushBlockHtml(
        `<div class="word-block ws-${sKey}" data-block-start="${blockStartLine}" data-block-end="${hLine}"${alignStyle}>${dragHandleHtml}${collapseBtn}${badgeHtml(sKey)}${headingNumHtml}<span class="word-editable-text" data-block-kind="heading" data-line-start="${hLine}" data-line-end="${hLine}" data-md-prefix="${escapeHtml(mdPrefix)}" data-md-suffix="${escapeHtml(rawSuffix)}">${renderInlineMarkdownWithKatex(displayBody, eqCtx)}</span></div>`,
        isDocTitle ? null : lvl,
        blockStartLine,
        hLine
      );
      i++;
      continue;
    }

    // Checklist / Task list item (- [ ] / - [x])
    const tm = line.match(/^(\s*)([-*+]\s+\[([ xX])\]\s)(.*)$/);
    if (tm) {
      inNumberedRun = false;
      const tLine = i;
      const ilvl = Math.min(3, Math.floor(tm[1].length / 2));
      const checked = tm[3].toLowerCase() === 'x';
      const mdPrefix = `${tm[1]}- [${checked ? 'x' : ' '}] `;
      const { text, styleKey, align, rawSuffix } = parseStyleAttr(tm[4]);
      const sKey = styleKey || pendingOverride || 'Normal';
      const taskStyle = `margin-left:${ilvl * 22}px${align ? `;text-align:${align}` : ''}`;
      mathCount += (text.match(/(?<!\\)\$[^\n$]+\$/g) || []).length;
      if (sKey !== 'Normal') styleCount++;
      pushBlockHtml(
        `<div class="word-block ws-task-row ws-${sKey}" data-block-start="${blockStartLine}" data-block-end="${tLine}" style="${taskStyle}">` +
          `${dragHandleHtml}` +
          `<input type="checkbox" class="word-task-checkbox" contenteditable="false" data-task-line="${tLine}" ${checked ? 'checked' : ''} />` +
          `<span class="word-editable-text${checked ? ' ws-task-done' : ''}" data-block-kind="task" data-line-start="${tLine}" data-line-end="${tLine}" data-md-prefix="${escapeHtml(mdPrefix)}" data-md-suffix="${escapeHtml(rawSuffix)}">${renderInlineMarkdownWithKatex(text, eqCtx)}</span>` +
        `</div>`,
        null,
        blockStartLine,
        tLine
      );
      i++;
      continue;
    }

    // Bullet list item (supports empty bullet line after Enter)
    const bm = line.match(/^(\s*)[-*+]\s(.*)$/);
    if (bm) {
      inNumberedRun = false;
      const bLine = i;
      const ilvl = Math.min(3, Math.floor(bm[1].length / 2));
      const mdPrefix = `${bm[1]}- `;
      const { text, styleKey, align, rawSuffix } = parseStyleAttr(bm[2]);
      const sKey = styleKey || pendingOverride || 'Parrafo-lista';
      const listStyle = `margin-left:${ilvl * 22}px${align ? `;text-align:${align}` : ''}`;
      mathCount += (text.match(/(?<!\\)\$[^\n$]+\$/g) || []).length;
      styleCount++;
      pushBlockHtml(
        `<div class="word-block ws-list-bullet ws-${sKey}" data-block-start="${blockStartLine}" data-block-end="${bLine}" style="${listStyle}">` +
          `${dragHandleHtml}` +
          `<span class="ws-list-marker" contenteditable="false">${ilvl % 2 === 0 ? '•' : '◦'}</span>` +
          `<div>${badgeHtml(sKey)}<span class="word-editable-text" data-block-kind="bullet" data-line-start="${bLine}" data-line-end="${bLine}" data-md-prefix="${escapeHtml(mdPrefix)}" data-md-suffix="${escapeHtml(rawSuffix)}">${renderInlineMarkdownWithKatex(text, eqCtx)}</span></div>` +
        `</div>`,
        null,
        blockStartLine,
        bLine
      );
      i++;
      continue;
    }

    // Numbered list item (supports empty numbered line after Enter)
    const nm = line.match(/^(\s*)\d+[.)]\s(.*)$/);
    if (nm) {
      const nLine = i;
      const ilvl = Math.min(3, Math.floor(nm[1].length / 2));
      if (!inNumberedRun) {
        numCounters = [0, 0, 0, 0];
        inNumberedRun = true;
      }
      numCounters[ilvl] += 1;
      for (let k = ilvl + 1; k < 4; k++) numCounters[k] = 0;

      const markerMatch = line.match(/^(\s*\d+[.)]\s)/);
      const mdPrefix = markerMatch ? markerMatch[1] : `${nm[1]}1. `;
      const { text, styleKey, align, rawSuffix } = parseStyleAttr(nm[2]);
      const sKey = styleKey || pendingOverride || 'Parrafo-numerado';
      const listStyle = `margin-left:${ilvl * 22}px${align ? `;text-align:${align}` : ''}`;
      mathCount += (text.match(/(?<!\\)\$[^\n$]+\$/g) || []).length;
      styleCount++;
      pushBlockHtml(
        `<div class="word-block ws-list-num ws-${sKey}" data-block-start="${blockStartLine}" data-block-end="${nLine}" style="${listStyle}">` +
          `${dragHandleHtml}` +
          `<span class="ws-list-marker" contenteditable="false">${numCounters[ilvl]}.</span>` +
          `<div>${badgeHtml(sKey)}<span class="word-editable-text" data-block-kind="numbered" data-line-start="${nLine}" data-line-end="${nLine}" data-md-prefix="${escapeHtml(mdPrefix)}" data-md-suffix="${escapeHtml(rawSuffix)}">${renderInlineMarkdownWithKatex(text, eqCtx)}</span></div>` +
        `</div>`,
        null,
        blockStartLine,
        nLine
      );
      i++;
      continue;
    }

    // Normal / Rev / OK / Caption paragraph (preserving trailing 2+ spaces as hard <br> break)
    inNumberedRun = false;
    const pStartLine = i;
    const pIndent = Math.min(3, Math.floor(((line.match(/^(\s*)/)?.[1] || '').length) / 2));
    const pPrefix = '  '.repeat(pIndent);
    const pLines = [{ raw: line, trimmed: lt }];
    i++;
    while (i < lines.length) {
      const nxt = lines[i].trim();
      if (
        !nxt ||
        nxt.startsWith('#') ||
        nxt.startsWith('$$') ||
        nxt.startsWith('|') ||
        /^<svg\b/i.test(nxt) ||
        /^!\[/.test(nxt) ||
        /^[-*+]\s/.test(nxt) ||
        /^\d+[.)]\s/.test(nxt) ||
        /^>\s?/.test(nxt) ||
        /^(-{3,}|_{3,}|\*{3,}|={2,})\s*$/.test(nxt) ||
        /^<!--\s*(?:style|pagebreak|columns|comment|table-layout|hidden):?/i.test(nxt) ||
        /^```/.test(nxt) ||
        /^\[TOC\]$/i.test(nxt) ||
        /^\[\^[^\]]+\]:\s+/.test(nxt)
      ) {
        break;
      }
      pLines.push({ raw: lines[i], trimmed: nxt });
      i++;
    }
    const pEndLine = i - 1;
    const joinedPara = pLines.reduce((acc, pl, idx) => {
      const hasBr = idx < pLines.length - 1 && / {2,}$/.test(pl.raw);
      return idx === 0 ? `${pl.trimmed}${hasBr ? '<br>' : ''}` : `${acc}${acc.endsWith('<br>') ? '' : ' '}${pl.trimmed}${hasBr ? '<br>' : ''}`;
    }, '');
    const { text, styleKey, align, rawSuffix } = parseStyleAttr(joinedPara);
    const sKey = styleKey || pendingOverride || 'Normal';
    const paraCss = `${pIndent > 0 ? `margin-left:${pIndent * 22}px;` : ''}${align ? `text-align:${align};` : ''}`;
    const paraStyleAttr = paraCss ? ` style="${paraCss}"` : '';
    mathCount += (text.match(/(?<!\\)\$[^\n$]+\$/g) || []).length;
    if (sKey !== 'Normal') styleCount++;
    pushBlockHtml(
      `<p class="word-block ws-${sKey}" data-block-start="${blockStartLine}" data-block-end="${pEndLine}"${paraStyleAttr}>${dragHandleHtml}${badgeHtml(sKey)}<span class="word-editable-text" data-block-kind="paragraph" data-line-start="${pStartLine}" data-line-end="${pEndLine}" data-md-prefix="${escapeHtml(pPrefix)}" data-md-suffix="${escapeHtml(rawSuffix)}">${renderInlineMarkdownWithKatex(text, eqCtx)}</span></p>`,
      null,
      blockStartLine,
      pEndLine
    );
  }

  flushSectionIfOpen(Math.max(0, lines.length - 1));

  // Append Footnotes block if any [^id] was referenced (or defined)
  const footnoteEntries = eqCtx.fnOrder.length
    ? eqCtx.fnOrder
    : Object.entries(footnoteDefs).map(([key, text], idx) => ({ key, num: idx + 1, text }));
  if (footnoteEntries.length > 0) {
    const fnRowsHtml = footnoteEntries
      .map(
        (fn) =>
          `<div id="word-fn-${escapeHtml(fn.key)}" class="word-footnote-row"><strong>[${escapeHtml(fn.num)}]</strong> ${escapeHtml(fn.text)}</div>`
      )
      .join('');
    const fnHtml = `<div class="word-block word-footnotes-box" contenteditable="false"><div class="word-footnotes-title">Notas al pie</div>${fnRowsHtml}</div>`;
    blocksOut.push({ startLine: lines.length, endLine: lines.length, hash: fnv1aHash(fnHtml), html: fnHtml });
  }

  state.activeComments = commentsCollected;
  state.cachedNormalizedMd = normalizedMd;
  state.cachedLines = lines;
  state.lastActiveStyleCounts = activeStyleCounts;
  state.lastOutlineHeadings = outlineHeadings;

  return {
    html:
      blocksOut.map((b) => b.html).join('\n') ||
      '<p class="muted-text">Empieza a escribir o abre un documento Word (.docx)...</p>',
    blocks: blocksOut,
    mathCount,
    styleCount,
    lineCount: lines.length,
    comments: commentsCollected,
  };
}

function updateEditorStatsOnly(md, overrideLineCount = null) {
  const len = (md || '').length;
  const lineCount = overrideLineCount ?? state.lineCount ?? (md ? computeLineOffsetsFast(md).length : 0);
  const wordsEst = len > 250000 ? Math.round(len / 5.8) : md.trim() ? md.trim().split(/\s+/).length : 0;
  const modeTag = lineCount >= 1200 ? '⚡ Modo Fluido · ' : '';
  el.editorStats.textContent = `${modeTag}${wordsEst} palabras · ${lineCount} líneas · edición en Word`;
}

function makeTextPatch(prevStr, nextStr) {
  const a = prevStr || '';
  const b = nextStr || '';
  const minLen = Math.min(a.length, b.length);
  let start = 0;
  while (start < minLen && a.charCodeAt(start) === b.charCodeAt(start)) start++;
  let endOffset = 0;
  while (
    endOffset < minLen - start &&
    a.charCodeAt(a.length - 1 - endOffset) === b.charCodeAt(b.length - 1 - endOffset)
  ) {
    endOffset++;
  }
  return {
    start,
    delLen: a.length - start - endOffset,
    ins: b.slice(start, b.length - endOffset),
  };
}

function applyTextPatch(baseStr, patch) {
  if (!patch) return baseStr || '';
  const s = baseStr || '';
  return s.slice(0, patch.start) + patch.ins + s.slice(patch.start + patch.delLen);
}

function resolveHistoryText(historyArr, targetIdx) {
  if (!Array.isArray(historyArr) || targetIdx < 0 || targetIdx >= historyArr.length) return '';
  let kIdx = targetIdx;
  while (kIdx > 0 && historyArr[kIdx].md === undefined && historyArr[kIdx].keyframe === undefined) {
    kIdx--;
  }
  let text = historyArr[kIdx]?.keyframe ?? historyArr[kIdx]?.md ?? '';
  for (let i = kIdx + 1; i <= targetIdx; i++) {
    const item = historyArr[i];
    if (item.keyframe !== undefined) text = item.keyframe;
    else if (item.md !== undefined) text = item.md;
    else if (item.patch) text = applyTextPatch(text, item.patch);
  }
  return text;
}

function updateUndoRedoButtons() {
  if (el.btnUndo) el.btnUndo.disabled = state.historyIndex <= 0;
  if (el.btnRedo) el.btnRedo.disabled = state.historyIndex >= state.history.length - 1;
}

function initHistory() {
  const md = el.markdownEditor?.value || '';
  state.history = [{ keyframe: md, selStart: 0, selEnd: 0, typing: false }];
  state.historyIndex = 0;
  state.lastTypingAt = 0;
  updateUndoRedoButtons();
}

function recordHistorySnapshot({ immediate = false } = {}) {
  if (state.isRestoringHistory || !el.markdownEditor) return;
  const md = el.markdownEditor.value || '';
  const curText = resolveHistoryText(state.history, state.historyIndex);
  const current = state.history[state.historyIndex];
  if (current && curText === md) return;

  const selStart = el.markdownEditor.selectionStart ?? 0;
  const selEnd = el.markdownEditor.selectionEnd ?? selStart;
  const now = Date.now();
  const isLarge = md.length > 150000;
  const maxSnapshots = isLarge ? 60 : 180;
  const mergeWindowMs = isLarge ? 1300 : 650;
  const keyframeStride = 20;
  const deltaChars = Math.abs(md.length - curText.length);
  const isSmallTyping = !immediate && deltaChars <= 80;

  if (state.historyIndex < state.history.length - 1) {
    state.history = state.history.slice(0, state.historyIndex + 1);
  }

  if (isSmallTyping && current?.typing && now - state.lastTypingAt < mergeWindowMs && state.history.length > 1) {
    const prevBase = resolveHistoryText(state.history, state.historyIndex - 1);
    const isKf = state.historyIndex % keyframeStride === 0;
    state.history[state.historyIndex] = isKf
      ? { keyframe: md, selStart, selEnd, typing: true }
      : { patch: makeTextPatch(prevBase, md), selStart, selEnd, typing: true };
    state.lastTypingAt = now;
  } else {
    const nextIdx = state.history.length;
    const isKf = nextIdx % keyframeStride === 0;
    state.history.push(
      isKf
        ? { keyframe: md, selStart, selEnd, typing: isSmallTyping }
        : { patch: makeTextPatch(curText, md), selStart, selEnd, typing: isSmallTyping }
    );
    if (state.history.length > maxSnapshots) {
      // Promote index 1 to a full keyframe before shifting index 0 so diffs never break
      if (state.history[1] && state.history[1].keyframe === undefined && state.history[1].md === undefined) {
        state.history[1] = {
          keyframe: resolveHistoryText(state.history, 1),
          selStart: state.history[1].selStart,
          selEnd: state.history[1].selEnd,
          typing: state.history[1].typing,
        };
      }
      state.history.shift();
    }
    state.historyIndex = state.history.length - 1;
    state.lastTypingAt = isSmallTyping ? now : 0;
  }
  updateUndoRedoButtons();
}

function restoreHistorySnapshot(snapIndex) {
  if (!el.markdownEditor || snapIndex < 0 || snapIndex >= state.history.length) return;
  const snap = state.history[snapIndex];
  const md = resolveHistoryText(state.history, snapIndex);
  state.isRestoringHistory = true;
  try {
    el.markdownEditor.value = md;
    state.activeWordLineRange = null;
    state.wordDirtyNeedsReindex = false;
    updateEditorAndPreview({ skipHistory: true });
    if (document.activeElement === el.markdownEditor) {
      const s = Math.min(snap.selStart ?? 0, md.length);
      const e = Math.min(snap.selEnd ?? s, md.length);
      el.markdownEditor.setSelectionRange(s, e);
    }
    syncEquationFromMarkdownCursor();
  } finally {
    state.isRestoringHistory = false;
  }
  updateUndoRedoButtons();
}

function performUndo() {
  if (state.historyIndex <= 0) return false;
  state.historyIndex -= 1;
  restoreHistorySnapshot(state.historyIndex);
  return true;
}

function performRedo() {
  if (state.historyIndex >= state.history.length - 1) return false;
  state.historyIndex += 1;
  restoreHistorySnapshot(state.historyIndex);
  return true;
}

function shiftBlockLineAttributes(node, delta) {
  if (!delta || !node) return;
  const bumpAttr = (elNode, attr) => {
    const v = elNode.getAttribute(attr);
    if (v !== null && v !== '') elNode.setAttribute(attr, String(Number(v) + delta));
  };
  bumpAttr(node, 'data-block-start');
  bumpAttr(node, 'data-block-end');
  bumpAttr(node, 'data-line-start');
  bumpAttr(node, 'data-line-end');
  node
    .querySelectorAll('[data-line-start],[data-line-end],[data-collapse-line],[data-task-line],[data-img-line]')
    .forEach((sub) => {
      bumpAttr(sub, 'data-line-start');
      bumpAttr(sub, 'data-line-end');
      bumpAttr(sub, 'data-collapse-line');
      bumpAttr(sub, 'data-task-line');
      bumpAttr(sub, 'data-img-line');
    });
}

function patchWordPreviewBlocks(renderRes) {
  if (!el.wordPreview) return;
  const newBlocks = renderRes.blocks || [];
  el.wordPreview.classList.toggle('large-doc-mode', (renderRes.lineCount || 0) >= 1200);

  const existingBlocks = Array.from(el.wordPreview.children).filter(
    (ch) => ch.id !== 'wordHeaderZone' && ch.id !== 'wordFooterZone' && ch.id !== 'wordPageGuides' && ch.classList.contains('word-block')
  );

  // Full replace when empty, small doc, or >120 changed blocks (e.g. initial open of 20k lines)
  if (!existingBlocks.length || !newBlocks.length) {
    el.wordPreview.innerHTML = renderRes.html;
    syncWordPageChromeZones();
    setupDeferredMathObserver();
    syncWordPageBreakGuides();
    return;
  }

  let prefix = 0;
  const minLen = Math.min(existingBlocks.length, newBlocks.length);
  while (prefix < minLen && existingBlocks[prefix].dataset.bh === newBlocks[prefix].hash) {
    prefix++;
  }

  let suffix = 0;
  while (
    suffix < minLen - prefix &&
    existingBlocks[existingBlocks.length - 1 - suffix].dataset.bh === newBlocks[newBlocks.length - 1 - suffix].hash
  ) {
    suffix++;
  }

  const removeCount = existingBlocks.length - prefix - suffix;
  const insertCount = newBlocks.length - prefix - suffix;

  if (removeCount === 0 && insertCount === 0) {
    syncWordPageChromeZones();
    syncWordPageBreakGuides();
    return;
  }

  if (removeCount > 120 || insertCount > 120) {
    el.wordPreview.innerHTML = renderRes.html;
    syncWordPageChromeZones();
    setupDeferredMathObserver();
    syncWordPageBreakGuides();
    return;
  }

  // Incremental DOM splice inside #wordPreview
  const footerZone = el.wordPreview.querySelector('#wordFooterZone');
  const afterNode =
    suffix > 0
      ? existingBlocks[existingBlocks.length - suffix]
      : footerZone || null;

  for (let idx = prefix; idx < existingBlocks.length - suffix; idx++) {
    existingBlocks[idx].remove();
  }

  if (insertCount > 0) {
    const tpl = document.createElement('template');
    tpl.innerHTML = newBlocks
      .slice(prefix, newBlocks.length - suffix)
      .map((b) => b.html)
      .join('\n');
    const frag = tpl.content;
    if (afterNode) el.wordPreview.insertBefore(frag, afterNode);
    else el.wordPreview.appendChild(frag);
  }

  // Re-index line numbers on trailing unchanged blocks if line counts shifted
  for (let s = 0; s < suffix; s++) {
    const node = existingBlocks[existingBlocks.length - suffix + s];
    const blk = newBlocks[newBlocks.length - suffix + s];
    const delta = blk.startLine - Number(node.dataset.blockStart || 0);
    if (delta !== 0) shiftBlockLineAttributes(node, delta);
  }

  syncWordPageChromeZones();
  setupDeferredMathObserver();
  syncWordPageBreakGuides();
}

function runIdleSecondaryUi(md) {
  if (state.idleWorkHandle && typeof cancelIdleCallback === 'function') {
    cancelIdleCallback(state.idleWorkHandle);
  }
  const exec = () => {
    renderStylesSidePane();
    renderOutlineSidePane(md);
    if (typeof renderCommentsSidePane === 'function') renderCommentsSidePane();
    if (typeof renderHistorySidePane === 'function') renderHistorySidePane();
    renderDocTabs();
    requestAnimationFrame(() => {
      renderWordRulers();
      syncWordPageBreakGuides();
    });
    if (typeof scheduleIndexedDbAutosave === 'function') scheduleIndexedDbAutosave();
    if ((state.lineCount || 0) >= 1500) {
      postWorkerTask('index', { text: md }).catch(() => {});
    }
  };
  if ((state.lineCount || 0) >= 1000 && typeof requestIdleCallback === 'function') {
    state.idleWorkHandle = requestIdleCallback(exec, { timeout: 450 });
  } else {
    exec();
  }
}

function updateEditorAndPreview({ immediateHistory = false, skipHistory = false } = {}) {
  const md = el.markdownEditor.value;
  const renderRes = renderWordPreview(md);
  patchWordPreviewBlocks(renderRes);
  state.lastRenderedBlockCount = el.wordPreview.children.length;
  state.tableSelection = null;

  if (el.commentsCount) el.commentsCount.textContent = String(renderRes.comments?.length || 0);

  const lineCount = renderRes.lineCount || 0;
  const wordsEst =
    md.length > 250000 ? Math.round(md.length / 5.8) : md.trim() ? md.trim().split(/\s+/).length : 0;
  const modeTag = lineCount >= 1200 ? '⚡ Modo Fluido · ' : '';
  el.editorStats.textContent = `${modeTag}${wordsEst} palabras · ${lineCount} líneas · ${renderRes.mathCount} fórmulas · ${renderRes.styleCount} bloques`;

  runIdleSecondaryUi(md);

  if (!skipHistory) {
    recordHistorySnapshot({ immediate: immediateHistory });
  }
}

function scheduleEditorSync({ immediate = false } = {}) {
  clearTimeout(state.renderDebounceTimer);
  const len = (el.markdownEditor?.value || '').length;
  const delay = immediate ? 0 : len > 250000 ? 220 : len > 45000 ? 110 : 40;
  if (delay === 0) {
    updateEditorAndPreview();
    return;
  }
  state.renderDebounceTimer = setTimeout(() => {
    updateEditorAndPreview();
  }, delay);
}

/* ==========================================================================
   Direct Word-Side Editing (Text, Lists, Headings & Tables -> Markdown)
   ========================================================================== */

function cssColorToHex(raw) {
  const s = String(raw || '').trim().toLowerCase();
  if (!s) return null;
  if (s.startsWith('#')) {
    if (s.length === 4) {
      return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`;
    }
    return s;
  }
  const rgbM = s.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/);
  if (rgbM) {
    const toHex = (n) => Number(n).toString(16).padStart(2, '0');
    return `#${toHex(rgbM[1])}${toHex(rgbM[2])}${toHex(rgbM[3])}`;
  }
  if (s === 'red') return '#dc2626';
  if (s === 'green') return '#15803d';
  return null;
}

function domNodeToInlineMarkdown(node) {
  if (!node) return '';
  if (node.nodeType === Node.TEXT_NODE) {
    return (node.nodeValue || '').replace(/\u00A0/g, ' ');
  }
  if (node.nodeType !== Node.ELEMENT_NODE) return '';

  const tag = node.tagName;
  if (node.dataset?.rawLatex) {
    return node.dataset.rawLatex;
  }
  if (tag === 'BR') return '<br>';

  let inner = '';
  for (const child of node.childNodes) {
    const chunk = domNodeToInlineMarkdown(child);
    if (
      child.nodeType === Node.ELEMENT_NODE &&
      (child.tagName === 'DIV' || child.tagName === 'P') &&
      inner &&
      !inner.endsWith('<br>')
    ) {
      inner += '<br>';
    }
    inner += chunk;
  }

  if (tag === 'STRONG' || tag === 'B') return inner ? `**${inner}**` : '';
  if (tag === 'EM' || tag === 'I') return inner ? `*${inner}*` : '';
  if (tag === 'U') return inner ? `<u>${inner}</u>` : '';
  if (tag === 'SUB') return inner ? `<sub>${inner}</sub>` : '';
  if (tag === 'SUP') return inner ? `<sup>${inner}</sup>` : '';
  if (tag === 'S' || tag === 'DEL' || tag === 'STRIKE') return inner ? `~~${inner}~~` : '';
  if (tag === 'CODE') return inner ? `\`${inner}\`` : '';
  if (tag === 'A') return `[${inner}](${node.getAttribute('href') || ''})`;
  if (tag === 'SPAN' || tag === 'FONT') {
    const props = [];
    const rawCol = node.style?.color || (tag === 'FONT' ? node.getAttribute('color') : '') || '';
    const hex = cssColorToHex(rawCol);
    if (hex && !['#111827', '#000000', '#201f1e'].includes(hex)) {
      props.push(`color:${hex}`);
    }
    const rawFont = (
      node.style?.fontFamily ||
      (tag === 'FONT' ? node.getAttribute('face') : '') ||
      ''
    )
      .split(',')[0]
      .replace(/^['"]|['"]$/g, '')
      .trim();
    if (
      rawFont &&
      /^[A-Za-z0-9 _-]+$/.test(rawFont) &&
      !/^(inherit|initial|unset|sans-serif|serif|monospace)$/i.test(rawFont) &&
      !rawFont.startsWith('KaTeX')
    ) {
      props.push(`font-family:${rawFont}`);
    }
    let sizePt = null;
    const rawSize = node.style?.fontSize || '';
    if (rawSize) {
      const mPt = rawSize.match(/^(\d+(?:\.\d+)?)pt$/i);
      const mPx = rawSize.match(/^(\d+(?:\.\d+)?)px$/i);
      const cand = mPt ? parseFloat(mPt[1]) : mPx ? Math.round(parseFloat(mPx[1]) * 0.75 * 2) / 2 : NaN;
      if (Number.isFinite(cand) && cand >= 6 && cand <= 72) sizePt = cand;
    } else if (tag === 'FONT' && node.getAttribute('size')) {
      const htmlSizes = { 1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 36 };
      sizePt = htmlSizes[Number(node.getAttribute('size'))] || null;
    }
    if (sizePt) props.push(`font-size:${sizePt}pt`);
    if (props.length > 0) {
      return inner ? `<span style="${props.join(';')}">${inner}</span>` : '';
    }
  }
  return inner;
}

function moveMarkdownBlock(srcStart, srcEnd, dstStart, dstEnd, placeAfter) {
  if (srcStart < 0 || srcEnd < srcStart) return;
  if (dstStart >= srcStart && dstEnd <= srcEnd) return;

  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  const moving = lines.slice(srcStart, srcEnd + 1);
  if (!moving.length) return;

  const isListBlock = (arr) =>
    arr.length === 1 && (/^(\s*)[-*+]\s/.test(arr[0]) || /^(\s*)\d+[.)]\s/.test(arr[0]));

  // Remove source lines and collapse any duplicate blank line left behind
  let removeFrom = srcStart;
  let removeCount = srcEnd - srcStart + 1;
  if (
    srcStart > 0 &&
    lines[srcStart - 1].trim() === '' &&
    srcEnd + 1 < lines.length &&
    lines[srcEnd + 1].trim() === ''
  ) {
    removeCount += 1;
  }
  lines.splice(removeFrom, removeCount);

  let adjDstStart = dstStart;
  let adjDstEnd = dstEnd;
  if (removeFrom < dstStart) {
    adjDstStart -= removeCount;
    adjDstEnd -= removeCount;
  }

  let insertAt = placeAfter ? adjDstEnd + 1 : adjDstStart;
  insertAt = Math.max(0, Math.min(lines.length, insertAt));

  const movingIsList = isListBlock(moving);
  const prevLine = insertAt > 0 ? lines[insertAt - 1] : null;
  const nextLine = insertAt < lines.length ? lines[insertAt] : null;
  const neighborPrevList = prevLine !== null && (/^(\s*)[-*+]\s/.test(prevLine) || /^(\s*)\d+[.)]\s/.test(prevLine));
  const neighborNextList = nextLine !== null && (/^(\s*)[-*+]\s/.test(nextLine) || /^(\s*)\d+[.)]\s/.test(nextLine));

  const toInsert = [];
  if (prevLine !== null && prevLine.trim() !== '' && !(movingIsList && neighborPrevList)) {
    toInsert.push('');
  }
  toInsert.push(...moving);
  if (nextLine !== null && nextLine.trim() !== '' && !(movingIsList && neighborNextList)) {
    toInsert.push('');
  }

  lines.splice(insertAt, 0, ...toInsert);
  const movedText = lines.join('\n');
  const movedIsHeading = moving.some((l) => /^#{1,4}\s+/.test(l.trim()));
  el.markdownEditor.value = movedIsHeading ? renumberMarkdownNumberedHeadings(movedText) : movedText;
  state.activeWordLineRange = null;
  state.wordDirtyNeedsReindex = false;
  updateEditorAndPreview({ immediateHistory: true });
}

function replaceMarkdownLineRange(lineStart, lineEnd, replacementLines, activeDomEl) {
  const curVal = el.markdownEditor.value || '';
  const lines =
    Array.isArray(state.cachedLines) && state.cachedNormalizedMd === curVal
      ? state.cachedLines
      : curVal.replace(/\r\n/g, '\n').split('\n');
  const prevLen = lineEnd - lineStart + 1;
  lines.splice(lineStart, prevLen, ...replacementLines);
  const updatedMd = lines.join('\n');
  state.cachedLines = lines;
  state.cachedNormalizedMd = updatedMd;
  state.lineCount = lines.length;
  el.markdownEditor.value = updatedMd;

  const delta = replacementLines.length - prevLen;
  if (activeDomEl) {
    activeDomEl.dataset.lineEnd = String(lineStart + replacementLines.length - 1);
  }
  if (delta !== 0 && el.wordPreview) {
    el.wordPreview.querySelectorAll('[data-line-start]').forEach((node) => {
      if (node === activeDomEl) return;
      const s = Number(node.dataset.lineStart);
      const e = Number(node.dataset.lineEnd);
      if (Number.isFinite(s) && s > lineStart) {
        node.dataset.lineStart = String(s + delta);
        if (Number.isFinite(e)) node.dataset.lineEnd = String(e + delta);
      }
    });
  }
  state.wordDirtyNeedsReindex = true;
  updateEditorStatsOnly(updatedMd);
  recordHistorySnapshot({ immediate: false });
}

function syncWordEditableToMarkdown(editableEl) {
  if (!editableEl || editableEl.dataset.lineStart === undefined) return;
  const lineStart = Number(editableEl.dataset.lineStart);
  const lineEnd = Number(editableEl.dataset.lineEnd ?? lineStart);
  const prefix = editableEl.dataset.mdPrefix || '';
  const suffix = editableEl.dataset.mdSuffix || '';

  let body = domNodeToInlineMarkdown(editableEl)
    .replace(/(<br>)+$/gi, '')
    .replace(/\r?\n/g, ' ')
    .trim();

  if (!body && prefix) body = ' ';
  const newLine = `${prefix}${body}${suffix}`;
  replaceMarkdownLineRange(lineStart, lineEnd, [newLine], editableEl);
  state.activeWordLineRange = {
    lineStart,
    lineEnd: lineStart,
    kind: editableEl.dataset.blockKind || 'paragraph',
  };
}

function extractTableBodyMatrix(tableWrap, colCount, serializeCell) {
  const bodyTrs = Array.from(tableWrap.querySelectorAll('tbody tr'));
  return bodyTrs.map((tr, rIdx) => {
    const rowNum = rIdx + 1;
    const rowArr = Array(colCount).fill(' ');
    tr.querySelectorAll('td[data-r][data-c]').forEach((td) => {
      const c = Number(td.dataset.c);
      if (Number.isFinite(c) && c >= 0 && c < colCount) {
        rowArr[c] = serializeCell(td);
      }
    });
    return rowArr;
  });
}

function syncWordTableToMarkdown(tableWrap) {
  if (!tableWrap || tableWrap.dataset.lineStart === undefined) return;
  const tStart = Number(tableWrap.dataset.lineStart);
  const tEnd = Number(tableWrap.dataset.lineEnd ?? tStart);
  const curLines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');

  const serializeCell = (cell) =>
    domNodeToInlineMarkdown(cell)
      .replace(/(<br>)+$/gi, '')
      .replace(/\r?\n/g, '<br>')
      .replace(/\|/g, '\\|')
      .trim() || ' ';

  const colCount = tableWrap.querySelectorAll('.wt-col-handle').length ||
    tableWrap.querySelectorAll('thead tr:not(.wt-col-bar) th:not(.wt-row-handle)').length;
  const headCells = Array(colCount).fill(' ');
  tableWrap.querySelectorAll('thead tr:not(.wt-col-bar) th[data-c]').forEach((th) => {
    const c = Number(th.dataset.c);
    if (Number.isFinite(c) && c >= 0 && c < colCount) headCells[c] = serializeCell(th);
  });
  if (!headCells.length) return;

  const bodyRows = extractTableBodyMatrix(tableWrap, colCount, serializeCell);

  const existingSep = curLines[tStart + 1];
  const sepCols = existingSep
    ? existingSep.replace(/^\|/, '').replace(/\|$/, '').split('|').length
    : 0;
  const sepLine =
    sepCols === headCells.length
      ? existingSep
      : `| ${headCells.map(() => '---').join(' | ')} |`;

  const tableLines = [
    `| ${headCells.join(' | ')} |`,
    sepLine,
    ...bodyRows.map((r) => `| ${r.join(' | ')} |`),
  ];

  replaceMarkdownLineRange(tStart, tEnd, tableLines, tableWrap);
  state.activeWordLineRange = {
    lineStart: tStart,
    lineEnd: tStart + tableLines.length - 1,
    kind: 'table',
  };
}

function getTableLayoutMeta(tableWrap) {
  try {
    const parsed = JSON.parse(tableWrap?.dataset?.tableLayout || '{}');
    return {
      fit: ['window', 'content', 'fixed'].includes(parsed.fit) ? parsed.fit : 'window',
      cols: Array.isArray(parsed.cols) ? parsed.cols.map((w) => Math.max(44, Math.round(Number(w) || 120))) : null,
      spans: Array.isArray(parsed.spans) && parsed.spans.length ? parsed.spans : null,
      vSpans: Array.isArray(parsed.vSpans) && parsed.vSpans.length ? parsed.vSpans : null,
      cellBg: parsed.cellBg && typeof parsed.cellBg === 'object' && Object.keys(parsed.cellBg).length ? parsed.cellBg : null,
    };
  } catch {
    return { fit: 'window', cols: null, spans: null, vSpans: null, cellBg: null };
  }
}

function serializeTableLayoutComment(layout) {
  if (!layout) return null;
  const hasCols = Array.isArray(layout.cols) && layout.cols.length;
  const hasSpans = Array.isArray(layout.spans) && layout.spans.length;
  const hasVSpans = Array.isArray(layout.vSpans) && layout.vSpans.length;
  const hasBg = layout.cellBg && typeof layout.cellBg === 'object' && Object.keys(layout.cellBg).length > 0;
  if (layout.fit === 'window' && !hasCols && !hasSpans && !hasVSpans && !hasBg) return null;
  const obj = { fit: layout.fit || 'window', cols: layout.cols || null };
  if (hasSpans) obj.spans = layout.spans;
  if (hasVSpans) obj.vSpans = layout.vSpans;
  if (hasBg) obj.cellBg = layout.cellBg;
  return `<!-- table-layout: ${JSON.stringify(obj)} -->`;
}

function upsertTableLayoutDirectiveInEditor(tableWrap, lay) {
  const tStart = Number(tableWrap.dataset.lineStart);
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  const commentLine = serializeTableLayoutComment(lay);
  let layLineIdx = -1;
  for (let k = Math.max(0, tStart - 2); k < tStart; k++) {
    if (/^<!--\s*table-layout:/i.test((lines[k] || '').trim())) {
      layLineIdx = k;
      break;
    }
  }
  if (commentLine) {
    if (layLineIdx !== -1) lines[layLineIdx] = commentLine;
    else lines.splice(tStart, 0, commentLine);
  } else if (layLineIdx !== -1) {
    lines.splice(layLineIdx, 1);
  }
  el.markdownEditor.value = lines.join('\n');
  updateEditorAndPreview({ immediateHistory: true });
}

function mergeOrSplitTableCell(tableWrap, rowIdx, colIdx, mode) {
  if (!tableWrap) return;
  syncWordTableToMarkdown(tableWrap);
  const lay = getTableLayoutMeta(tableWrap);
  const tStart = Number(tableWrap.dataset.lineStart);
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  const headCols = (lines[tStart] || '').replace(/^\|/, '').replace(/\|$/, '').split(/(?<!\\)\|/).length;
  const bodyRowsCount = tableWrap.querySelectorAll('tbody tr').length;
  const spans = Array.isArray(lay.spans) ? lay.spans.map((s) => [...s]) : [];
  const vSpans = Array.isArray(lay.vSpans) ? lay.vSpans.map((s) => [...s]) : [];
  const existingIdx = spans.findIndex((s) => s[0] === rowIdx && s[1] === colIdx);
  const existingVIdx = vSpans.findIndex((s) => s[0] === rowIdx && s[1] === colIdx);

  if (mode === 'merge-right') {
    const curSpan = existingIdx !== -1 ? Number(spans[existingIdx][2]) || 1 : 1;
    if (colIdx + curSpan >= headCols) {
      showToast('No hay celda a la derecha para combinar', 'info');
      return;
    }
    if (existingIdx !== -1) spans[existingIdx][2] = curSpan + 1;
    else spans.push([rowIdx, colIdx, 2]);
  } else if (mode === 'merge-down') {
    if (rowIdx < 1) {
      showToast('La combinación vertical aplica a filas de cuerpo (debajo de la cabecera)', 'info');
      return;
    }
    const curVSpan = existingVIdx !== -1 ? Number(vSpans[existingVIdx][2]) || 1 : 1;
    if (rowIdx + curVSpan > bodyRowsCount) {
      showToast('No hay celda inferior para combinar', 'info');
      return;
    }
    if (existingVIdx !== -1) vSpans[existingVIdx][2] = curVSpan + 1;
    else vSpans.push([rowIdx, colIdx, 2]);
  } else if (mode === 'split') {
    if (existingIdx === -1 && existingVIdx === -1) {
      showToast('Esta celda no está combinada', 'info');
      return;
    }
    if (existingIdx !== -1) spans.splice(existingIdx, 1);
    if (existingVIdx !== -1) vSpans.splice(existingVIdx, 1);
  }
  lay.spans = spans.length ? spans : null;
  lay.vSpans = vSpans.length ? vSpans : null;
  upsertTableLayoutDirectiveInEditor(tableWrap, lay);
}

function setTableCellBgColor(tableWrap, rowIdx, colIdx, hexColor) {
  if (!tableWrap) return;
  syncWordTableToMarkdown(tableWrap);
  const lay = getTableLayoutMeta(tableWrap);
  const bg = { ...(lay.cellBg || {}) };
  if (hexColor) bg[`${rowIdx}:${colIdx}`] = hexColor;
  else delete bg[`${rowIdx}:${colIdx}`];
  lay.cellBg = Object.keys(bg).length ? bg : null;
  upsertTableLayoutDirectiveInEditor(tableWrap, lay);
}

function serializeTableWrapLines(tableWrap) {
  const serializeCell = (cell) =>
    domNodeToInlineMarkdown(cell)
      .replace(/(<br>)+$/gi, '')
      .replace(/\r?\n/g, '<br>')
      .replace(/\|/g, '\\|')
      .trim() || ' ';
  const colCount = tableWrap.querySelectorAll('.wt-col-handle').length ||
    tableWrap.querySelectorAll('thead tr:not(.wt-col-bar) th:not(.wt-row-handle)').length;
  const headCells = Array(colCount).fill(' ');
  const aligns = Array(colCount).fill('---');
  tableWrap.querySelectorAll('thead tr:not(.wt-col-bar) th[data-c]').forEach((th) => {
    const c = Number(th.dataset.c);
    if (Number.isFinite(c) && c >= 0 && c < colCount) {
      headCells[c] = serializeCell(th);
      const a = (th.style?.textAlign || '').toLowerCase();
      aligns[c] = a === 'center' ? ':---:' : a === 'right' ? '---:' : '---';
    }
  });
  if (!headCells.length) return [];
  const bodyRows = extractTableBodyMatrix(tableWrap, colCount, serializeCell);
  const out = [];
  const layComment = serializeTableLayoutComment(getTableLayoutMeta(tableWrap));
  if (layComment) out.push(layComment);
  out.push(
    `| ${headCells.join(' | ')} |`,
    `| ${aligns.join(' | ')} |`,
    ...bodyRows.map((r) => `| ${r.join(' | ')} |`)
  );
  return out;
}

function syncAllWordBlocksToMarkdown() {
  if (!el.wordPreview) return;
  const blocksOut = [];
  const children = Array.from(el.wordPreview.children);

  for (const node of children) {
    if (node.classList.contains('word-chrome-zone')) continue;
    if (node.dataset?.blockKind === 'raw' && node.dataset.rawMd !== undefined) {
      blocksOut.push(node.dataset.rawMd);
      continue;
    }
    if (node.classList.contains('word-table-wrap')) {
      const tLines = serializeTableWrapLines(node);
      if (tLines.length) blocksOut.push(tLines.join('\n'));
      continue;
    }
    const editable = node.classList.contains('word-editable-text')
      ? node
      : node.querySelector('.word-editable-text');
    if (editable) {
      const prefix = editable.dataset.mdPrefix || '';
      const suffix = editable.dataset.mdSuffix || '';
      const body = domNodeToInlineMarkdown(editable)
        .replace(/(<br>)+$/gi, '')
        .replace(/\r?\n/g, ' ')
        .trim();
      if (body || prefix) {
        blocksOut.push(`${prefix}${body}${suffix}`);
      } else {
        blocksOut.push('');
      }
      continue;
    }
    const fallbackText = domNodeToInlineMarkdown(node).replace(/(<br>)+$/gi, '').trim();
    if (fallbackText) blocksOut.push(fallbackText);
  }

  // Merge adjacent list items with single newline; separate other blocks with blank lines
  const outLines = [];
  for (let k = 0; k < blocksOut.length; k++) {
    const cur = blocksOut[k];
    const prev = k > 0 ? blocksOut[k - 1] : null;
    const isList = (s) => /^(\s*)[-*+]\s/.test(s) || /^(\s*)\d+[.)]\s/.test(s);
    if (prev !== null && !(isList(prev) && isList(cur))) {
      outLines.push('');
    }
    outLines.push(cur);
  }

  const nextMd = outLines.join('\n');
  el.markdownEditor.value = nextMd;
  state.wordDirtyNeedsReindex = true;
  updateEditorStatsOnly(nextMd);
  recordHistorySnapshot({ immediate: false });
}

function hideTableSelectionFloat() {
  el.wtSelectionFloat?.classList.add('hidden');
}

function updateTableSelectionFloat() {
  const bar = el.wtSelectionFloat;
  const sel = state.tableSelection;
  if (!bar || !sel || !sel.tableWrap || !document.body.contains(sel.tableWrap)) {
    hideTableSelectionFloat();
    return;
  }
  const { tableWrap, mode, rows, cols } = sel;
  if (!['row', 'col', 'table'].includes(mode)) {
    hideTableSelectionFloat();
    return;
  }

  let anchorEl = null;
  if (mode === 'table') {
    anchorEl = tableWrap.querySelector('.wt-corner-sel');
    bar.innerHTML =
      `<button type="button" class="wt-float-btn" data-wt-float="copy-sel">📋 Copiar tabla</button>` +
      `<button type="button" class="wt-float-btn" data-wt-float="clear-sel">🧹 Vaciar celdas</button>` +
      `<button type="button" class="wt-float-btn wt-danger" data-wt-float="del-table">🗑 Eliminar tabla</button>`;
  } else if (mode === 'col') {
    const firstCol = Math.min(...cols);
    anchorEl = tableWrap.querySelector(`.wt-col-handle[data-col="${firstCol}"]`);
    bar.innerHTML =
      `<button type="button" class="wt-float-btn" data-wt-float="copy-sel">📋 Copiar columna</button>` +
      `<button type="button" class="wt-float-btn" data-wt-float="ins-before">⬅ + Izq</button>` +
      `<button type="button" class="wt-float-btn" data-wt-float="ins-after">➡ + Der</button>` +
      `<button type="button" class="wt-float-btn wt-danger" data-wt-float="del-sel">🗑 Eliminar columna</button>`;
  } else if (mode === 'row') {
    const firstRow = Math.min(...rows);
    anchorEl = tableWrap.querySelector(`.wt-row-handle[data-row="${firstRow}"]`);
    bar.innerHTML =
      `<button type="button" class="wt-float-btn" data-wt-float="copy-sel">📋 Copiar fila</button>` +
      `<button type="button" class="wt-float-btn" data-wt-float="ins-before">⬆ + Arriba</button>` +
      `<button type="button" class="wt-float-btn" data-wt-float="ins-after">⬇ + Abajo</button>` +
      `<button type="button" class="wt-float-btn wt-danger" data-wt-float="del-sel">🗑 Eliminar fila</button>`;
  }

  if (!anchorEl) {
    hideTableSelectionFloat();
    return;
  }
  const r = anchorEl.getBoundingClientRect();
  const twRect = tableWrap.getBoundingClientRect();
  const tblEl = tableWrap.querySelector('.word-table');
  const tblRect = tblEl ? tblEl.getBoundingClientRect() : twRect;
  bar.classList.remove('hidden');
  const bw = bar.offsetWidth || 280;
  const bh = bar.offsetHeight || 32;
  const left = Math.max(8, Math.min(window.innerWidth - bw - 8, mode === 'col' ? r.left : tblRect.left + 26));
  const anchorTop = Math.min(twRect.top, tblRect.top);
  const top = anchorTop - bh - 6 >= 8 ? anchorTop - bh - 6 : tblRect.bottom + 8;
  bar.style.left = `${Math.round(left)}px`;
  bar.style.top = `${Math.round(top)}px`;
}

function clearTableCellSelection() {
  if (!el.wordPreview) return;
  el.wordPreview
    .querySelectorAll('.wt-cell-selected, .wt-corner-sel.active, .wt-col-handle.active, .wt-row-handle.active')
    .forEach((n) => n.classList.remove('wt-cell-selected', 'active'));
  state.tableSelection = null;
  hideTableSelectionFloat();
}

function selectTableCells(tableWrap, { mode, rows = new Set(), cols = new Set() }) {
  clearTableCellSelection();
  if (!tableWrap) return;
  const cells = tableWrap.querySelectorAll('th[data-r][data-c], td[data-r][data-c]');
  cells.forEach((cell) => {
    const r = Number(cell.dataset.r);
    const c = Number(cell.dataset.c);
    const match =
      mode === 'table' ||
      (mode === 'row' && rows.has(r)) ||
      (mode === 'col' && cols.has(c)) ||
      (mode === 'rect' && rows.has(r) && cols.has(c));
    if (match) cell.classList.add('wt-cell-selected');
  });

  if (mode === 'table') {
    tableWrap.querySelector('.wt-corner-sel')?.classList.add('active');
  } else if (mode === 'col') {
    cols.forEach((c) => tableWrap.querySelector(`.wt-col-handle[data-col="${c}"]`)?.classList.add('active'));
  } else if (mode === 'row') {
    rows.forEach((r) => tableWrap.querySelector(`.wt-row-handle[data-row="${r}"]`)?.classList.add('active'));
  }

  state.tableSelection = { tableWrap, mode, rows, cols };
  updateTableSelectionFloat();
}

/* ==========================================================================
   Vertical Word Styles Panel (Inspect, Edit, Duplicate, Delete, Create)
   ========================================================================== */

function syncDynamicStylesCss() {
  if (!el.customWordStylesCss) return;
  const rules = state.stylesRegistry
    .filter((st) => st.kind !== 'table' && st.kind !== 'image')
    .map((st) => {
      const hex = `#${String(st.color || '111827').replace('#', '')}`;
      const sizeRule = st.sizePt ? `font-size: ${(st.sizePt * 1.333).toFixed(1)}px;` : '';
      const fontRule =
        st.fontFamily && /^[A-Za-z0-9 _-]+$/.test(st.fontFamily)
          ? `font-family: '${st.fontFamily}', sans-serif;`
          : '';
      const boldRule = st.bold !== undefined ? `font-weight: ${st.bold ? 700 : 400};` : '';
      const italicRule = st.italic !== undefined ? `font-style: ${st.italic ? 'italic' : 'normal'};` : '';
      return `.ws-${st.key} { color: ${hex} !important; ${fontRule} ${sizeRule} ${boldRule} ${italicRule} }`;
    });
  el.customWordStylesCss.textContent = rules.join('\n');
}

function scanActiveStylesInDocument(md) {
  const norm = (md || '').replace(/\r\n/g, '\n');
  if (norm === state.cachedNormalizedMd && state.lastActiveStyleCounts && Object.keys(state.lastActiveStyleCounts).length > 0) {
    return state.lastActiveStyleCounts;
  }
  const counts = {};
  const bump = (k) => {
    const canon = resolveCanonicalStyleKey(k, state.stylesRegistry) || k || 'Normal';
    counts[canon] = (counts[canon] || 0) + 1;
  };

  const lines = (md || '').replace(/\r\n/g, '\n').split('\n');
  let i = 0;
  while (i < lines.length) {
    const lt = lines[i].trim();
    if (!lt) { i++; continue; }
    if (/^<!--\s*hidden\b/i.test(lt)) {
      while (i < lines.length && !/-->/.test(lines[i])) i++;
      if (i < lines.length) i++;
      continue;
    }
    if (/^(?:-{3,}|_{3,}|\*{3,}|<!--\s*(?:pagebreak|comment|table-layout|columns):?[^>]*-->|\[TOC\]|\[\^[^\]]+\]:|\S+:\s*)$/i.test(lt)) {
      i++;
      continue;
    }
    let override = null;
    const cm = lt.match(/^<!--\s*style:\s*(.+?)\s*-->$/i);
    if (cm) {
      override = resolveCanonicalStyleKey(cm[1], state.stylesRegistry);
      i++;
      if (i >= lines.length) break;
    }
    const line = lines[i];
    const cur = line.trim();
    if (cur.startsWith('$$')) {
      if (!(cur.length > 4 && cur.endsWith('$$'))) {
        i++;
        while (i < lines.length && !lines[i].includes('$$')) i++;
      }
      i++;
      continue;
    }
    if (/^<svg\b/i.test(cur)) {
      while (!/<\/svg>/i.test(lines[i]) && i + 1 < lines.length) i++;
      i++;
      bump('Imagen');
      continue;
    }
    const imgM = cur.match(/^!\[([^\]]*)\]\(([^)]+)\)(?:\s+\{\.([A-Za-z0-9_-]+)\})?$/);
    if (imgM) {
      bump(imgM[3] || override || 'Imagen');
      i++;
      continue;
    }
    if (cur.startsWith('|') && i + 1 < lines.length && /^\s*\|?[\s:|-]+\|[\s:|-]*$/.test(lines[i + 1])) {
      bump(override || 'Tabla');
      i += 2;
      while (i < lines.length && lines[i].trim().startsWith('|')) i++;
      continue;
    }
    const hm = cur.match(/^(#{1,6})\s+(.+)$/);
    if (hm) {
      const { text, styleKey } = parseStyleAttr(hm[2]);
      const hasOutlineNum = Boolean(parseNumberedHeadingPrefix(text));
      const resolvedKey =
        hasOutlineNum && (!styleKey || /^Titulo[1-4]$/.test(styleKey))
          ? `Titulo${hm[1].length}-Num`
          : styleKey || override || `Titulo${hm[1].length}`;
      bump(resolvedKey);
      i++;
      continue;
    }
    const bm = line.match(/^(\s*)[-*+]\s(.*)$/);
    if (bm) {
      const { styleKey } = parseStyleAttr(bm[2]);
      bump(styleKey || override || 'Parrafo-lista');
      i++;
      continue;
    }
    const nm = line.match(/^(\s*)\d+[.)]\s(.*)$/);
    if (nm) {
      const { styleKey } = parseStyleAttr(nm[2]);
      bump(styleKey || override || 'Parrafo-numerado');
      i++;
      continue;
    }
    const pLines = [cur];
    i++;
    while (i < lines.length) {
      const nxt = lines[i].trim();
      if (!nxt || nxt.startsWith('#') || nxt.startsWith('$$') || nxt.startsWith('|') || /^<svg\b/i.test(nxt) || /^!\[/.test(nxt) || /^[-*+]\s/.test(nxt) || /^\d+[.)]\s/.test(nxt) || /^<!--\s*style:/i.test(nxt)) break;
      pLines.push(nxt);
      i++;
    }
    const { styleKey } = parseStyleAttr(pLines.join(' '));
    bump(styleKey || override || 'Normal');
  }
  return counts;
}

function setStylesPaneOpen(open) {
  if (!el.stylesSidePane) return;
  el.stylesSidePane.classList.toggle('hidden', !open);
  el.btnOpenStylesFromRibbon?.classList.toggle('active', open && state.sideTab === 'styles');
  if (open) renderStylesSidePane();
}

function mergeImportedStylesFromDocx(importedStyles = []) {
  if (!Array.isArray(importedStyles) || importedStyles.length === 0) return;
  for (const imp of importedStyles) {
    const existing = state.stylesRegistry.find((s) => s.key === imp.key || s.wordStyleId === imp.wordStyleId);
    if (!existing) {
      state.stylesRegistry.push({ ...imp, isBuiltIn: false });
    }
  }
  syncDynamicStylesCss();
}

function renderStylesSidePane() {
  if (!el.stylesPaneList) return;
  const counts = scanActiveStylesInDocument(el.markdownEditor?.value || '');
  const activeCount = Object.keys(counts).filter((k) => counts[k] > 0).length;
  if (el.stylesActiveCount) {
    el.stylesActiveCount.textContent = `${activeCount} activo${activeCount === 1 ? '' : 's'}`;
  }

  el.stylesFilterBtns.forEach((b) => b.classList.toggle('active', b.dataset.stylesFilter === state.stylesFilter));

  const items = state.stylesRegistry.filter((st) =>
    state.stylesFilter === 'all' ? true : (counts[st.key] || 0) > 0
  );

  // Sort active styles first by usage count descending
  const sorted = [...items].sort((a, b) => (counts[b.key] || 0) - (counts[a.key] || 0));

  el.stylesPaneList.innerHTML = '';
  if (sorted.length === 0) {
    el.stylesPaneList.innerHTML = '<div class="muted-text" style="padding:10px;">No hay estilos activos con este filtro.</div>';
    return;
  }

  for (const st of sorted) {
    const used = counts[st.key] || 0;
    const card = document.createElement('div');
    card.className = `style-pane-card${used > 0 ? ' is-used' : ''}`;

    const mainBtn = document.createElement('button');
    mainBtn.type = 'button';
    mainBtn.className = 'sp-card-main';
    mainBtn.title = `Aplicar estilo "${st.wordName}" a la selección actual`;
    mainBtn.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
    });
    mainBtn.addEventListener('click', () => applyWordStyleToSelection(st.key));

    const nameEl = document.createElement('span');
    nameEl.className = 'sp-card-name';
    nameEl.textContent = st.wordName;
    nameEl.style.color = `#${String(st.color || '111827').replace('#', '')}`;
    if (st.bold) nameEl.style.fontWeight = '700';
    if (st.italic) nameEl.style.fontStyle = 'italic';

    const metaEl = document.createElement('span');
    metaEl.className = 'sp-card-meta';
    metaEl.innerHTML = `<span class="sp-usage-tag">${used} uso${used === 1 ? '' : 's'}</span><span>.${escapeHtml(st.key)}</span>`;

    mainBtn.appendChild(nameEl);
    mainBtn.appendChild(metaEl);

    const ops = document.createElement('div');
    ops.className = 'sp-card-ops';

    const btnEdit = document.createElement('button');
    btnEdit.type = 'button';
    btnEdit.className = 'sp-op-btn';
    btnEdit.title = 'Editar estilo';
    btnEdit.textContent = '✏';
    btnEdit.addEventListener('click', () => openStyleModal(st.key));

    const btnDup = document.createElement('button');
    btnDup.type = 'button';
    btnDup.className = 'sp-op-btn';
    btnDup.title = 'Duplicar estilo';
    btnDup.textContent = '⧉';
    btnDup.addEventListener('click', () => duplicateStyleByKey(st.key));

    const btnDel = document.createElement('button');
    btnDel.type = 'button';
    btnDel.className = 'sp-op-btn sp-del';
    btnDel.title = 'Borrar estilo';
    btnDel.textContent = '🗑';
    btnDel.addEventListener('click', () => deleteStyleByKey(st.key));

    ops.appendChild(btnEdit);
    ops.appendChild(btnDup);
    ops.appendChild(btnDel);

    card.appendChild(mainBtn);
    card.appendChild(ops);
    el.stylesPaneList.appendChild(card);
  }
}

function openStyleModal(styleKey = null) {
  if (!el.styleModal) return;
  state.editingStyleKey = styleKey;
  const st = styleKey ? state.stylesRegistry.find((s) => s.key === styleKey) : null;
  if (el.styleModalTitle) {
    el.styleModalTitle.textContent = st ? `Editar estilo: ${st.wordName}` : 'Nuevo estilo de Word';
  }
  el.styleEditName.value = st ? st.wordName : 'Nuevo Estilo';
  el.styleEditBasedOn.value = st?.basedOn || 'Normal';
  const rawHex = String(st?.color || '111827').replace('#', '');
  el.styleEditColor.value = `#${rawHex.padEnd(6, '0').slice(0, 6).toLowerCase()}`;
  el.styleEditSize.value = String(st?.sizePt || 11);
  el.styleEditBold.checked = Boolean(st?.bold);
  el.styleEditItalic.checked = Boolean(st?.italic);
  if (el.styleEditKeyInfo) {
    el.styleEditKeyInfo.textContent = st ? `Identificador Markdown: {.${st.key}}` : 'Se creará un nuevo identificador {.Estilo}';
  }
  el.styleModal.classList.remove('hidden');
  el.styleEditName.focus();
}

function saveStyleModal() {
  const name = (el.styleEditName.value || '').trim();
  if (!name) {
    showToast('Introduce un nombre para el estilo', 'info');
    return;
  }
  const basedOn = el.styleEditBasedOn.value || 'Normal';
  const color = (el.styleEditColor.value || '#111827').replace('#', '').toUpperCase();
  const sizePt = Math.max(8, Math.min(48, parseFloat(el.styleEditSize.value) || 11));
  const bold = el.styleEditBold.checked;
  const italic = el.styleEditItalic.checked;

  if (state.editingStyleKey) {
    const st = state.stylesRegistry.find((s) => s.key === state.editingStyleKey);
    if (st) {
      st.wordName = name;
      st.basedOn = basedOn;
      st.color = color;
      st.sizePt = sizePt;
      st.bold = bold;
      st.italic = italic;
    }
    showToast(`Estilo "${name}" actualizado`, 'success');
  } else {
    let baseKey = name.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'Estilo';
    let key = baseKey;
    let n = 2;
    while (state.stylesRegistry.some((s) => s.key === key)) {
      key = `${baseKey}-${n++}`;
    }
    const kind = basedOn === 'Parrafolista' ? 'list-bullet' : basedOn === 'Parrafonumerado' ? 'list-num' : 'paragraph';
    state.stylesRegistry.push({
      key,
      wordStyleId: key.replace(/[^A-Za-z0-9]/g, ''),
      wordName: name,
      kind,
      basedOn,
      color,
      sizePt,
      bold,
      italic,
      isBuiltIn: false,
    });
    showToast(`Estilo "${name}" (.${key}) creado`, 'success');
  }

  el.styleModal.classList.add('hidden');
  syncDynamicStylesCss();
  if (typeof syncHiddenStylesInMarkdownEditor === 'function') syncHiddenStylesInMarkdownEditor();
  updateEditorAndPreview({ skipHistory: true });
}

function duplicateStyleByKey(styleKey) {
  const orig = state.stylesRegistry.find((s) => s.key === styleKey);
  if (!orig) return;
  let n = 2;
  let nextKey = `${orig.key}-copia`;
  while (state.stylesRegistry.some((s) => s.key === nextKey)) {
    nextKey = `${orig.key}-copia-${n++}`;
  }
  state.stylesRegistry.push({
    ...orig,
    key: nextKey,
    wordStyleId: nextKey.replace(/[^A-Za-z0-9]/g, ''),
    wordName: `${orig.wordName} (copia)`,
    basedOn: orig.basedOn || orig.wordStyleId || 'Normal',
    isBuiltIn: false,
  });
  syncDynamicStylesCss();
  renderStylesSidePane();
  showToast(`Estilo duplicado: ${orig.wordName} (copia)`, 'success');
}

function deleteStyleByKey(styleKey) {
  if (styleKey === 'Normal') {
    showToast('El estilo base "Normal" no se puede borrar', 'info');
    return;
  }
  const idx = state.stylesRegistry.findIndex((s) => s.key === styleKey);
  if (idx === -1) return;
  const removed = state.stylesRegistry[idx];
  state.stylesRegistry.splice(idx, 1);

  // Reassign blocks in Markdown currently tagged with {.styleKey} back to Normal/list base
  const fallback =
    removed.kind === 'list-bullet'
      ? 'Parrafo-lista'
      : removed.kind === 'list-num'
        ? 'Parrafo-numerado'
        : 'Normal';
  const md = el.markdownEditor.value || '';
  const tagRe = new RegExp(`\\s*\\{\\.${styleKey.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\}`, 'g');
  const attrRe = new RegExp(`<!--\\s*style:\\s*${styleKey.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*-->\\n?`, 'gi');
  const nextMd = md
    .replace(tagRe, fallback === 'Normal' || fallback === 'Parrafo-lista' || fallback === 'Parrafo-numerado' ? '' : ` {.${fallback}}`)
    .replace(attrRe, '');

  if (nextMd !== md) {
    el.markdownEditor.value = nextMd;
  }
  syncDynamicStylesCss();
  updateEditorAndPreview({ immediateHistory: true });
  showToast(`Estilo "${removed.wordName}" borrado`, 'info');
}

function setSidePaneTab(tab) {
  const valid = ['styles', 'outline', 'comments', 'history'].includes(tab) ? tab : 'styles';
  state.sideTab = valid;
  el.sideTabBtns.forEach((b) => b.classList.toggle('active', b.dataset.sideTab === state.sideTab));
  el.sidePanelStylesBody?.classList.toggle('hidden', state.sideTab !== 'styles');
  el.sidePanelOutlineBody?.classList.toggle('hidden', state.sideTab !== 'outline');
  el.sidePanelCommentsBody?.classList.toggle('hidden', state.sideTab !== 'comments');
  el.sidePanelHistoryBody?.classList.toggle('hidden', state.sideTab !== 'history');
  if (el.btnNewStyle) el.btnNewStyle.classList.toggle('hidden', state.sideTab !== 'styles');
  if (state.sideTab === 'outline') renderOutlineSidePane(el.markdownEditor?.value || '');
  else if (state.sideTab === 'comments') renderCommentsSidePane();
  else if (state.sideTab === 'history') renderHistorySidePane();
  else renderStylesSidePane();
}

function renderCommentsSidePane() {
  if (!el.commentsPaneList) return;
  const list = state.activeComments || [];
  if (el.commentsPaneCount) {
    el.commentsPaneCount.textContent = `${list.length} comentario${list.length === 1 ? '' : 's'}`;
  }
  el.commentsPaneList.innerHTML = '';
  if (!list.length) {
    el.commentsPaneList.innerHTML =
      '<div class="muted-text" style="padding:10px;">Sin comentarios de revisión. Usa "+ Comentar" o Insertar → Bloques → Comentario.</div>';
    return;
  }
  list.forEach((cm) => {
    const card = document.createElement('div');
    card.className = 'style-pane-card';
    card.innerHTML = `
      <div class="style-pane-card-head">
        <strong>💬 ${escapeHtml(cm.author || 'Revisor')}</strong>
        <span class="muted-text">${escapeHtml(cm.date || '')}</span>
      </div>
      <div style="font-size:12px;margin:4px 0 6px;color:var(--text-primary);">${escapeHtml(cm.text)}</div>
      <div class="style-pane-card-actions">
        <button type="button" class="r-btn-sm" data-cm-act="jump">Ir al bloque</button>
        <button type="button" class="r-btn-sm" data-cm-act="resolve">✓ Resolver</button>
      </div>`;
    card.querySelector('[data-cm-act="jump"]')?.addEventListener('click', () => {
      const targetBlk = el.wordPreview?.querySelector(`.word-block[data-block-start="${cm.commentLine}"], .word-comment-chip[data-comment-idx="${cm.idx}"]`);
      targetBlk?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    });
    card.querySelector('[data-cm-act="resolve"]')?.addEventListener('click', () => {
      const lines = (el.markdownEditor?.value || '').replace(/\r\n/g, '\n').split('\n');
      if (cm.commentLine >= 0 && cm.commentLine < lines.length && /^<!--\s*comment:/i.test(lines[cm.commentLine].trim())) {
        lines.splice(cm.commentLine, 1);
        el.markdownEditor.value = lines.join('\n');
        updateEditorAndPreview({ immediateHistory: true });
        showToast('Comentario resuelto y eliminado', 'info', 1800);
      }
    });
    el.commentsPaneList.appendChild(card);
  });
}

function saveManualSnapshot(label = null) {
  if (!state.activeTabId || !el.markdownEditor) return;
  const list = state.docSnapshots[state.activeTabId] || [];
  const md = el.markdownEditor.value || '';
  if (list[0]?.md === md && !label) return;
  const timeStr = new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
  list.unshift({
    ts: Date.now(),
    label: label || `Punto ${timeStr} (${state.lineCount || 1} lín.)`,
    md,
  });
  if (list.length > 15) list.length = 15;
  state.docSnapshots[state.activeTabId] = list;
  renderHistorySidePane();
  scheduleIndexedDbAutosave();
}

function computeSyncLineDiffPreview(oldText, newText, maxOps = 120) {
  const a = (oldText || '').replace(/\r\n/g, '\n').split('\n');
  const b = (newText || '').replace(/\r\n/g, '\n').split('\n');
  let prefix = 0;
  const minLen = Math.min(a.length, b.length);
  while (prefix < minLen && a[prefix] === b[prefix]) prefix++;
  let suffix = 0;
  while (suffix < minLen - prefix && a[a.length - 1 - suffix] === b[b.length - 1 - suffix]) suffix++;
  const aMid = a.slice(prefix, a.length - suffix);
  const bMid = b.slice(prefix, b.length - suffix);
  if (!aMid.length && !bMid.length) return { identical: true, added: 0, removed: 0, hunks: [] };
  const hunks = [];
  for (let i = 0; i < Math.min(aMid.length, Math.floor(maxOps / 2)); i++) {
    hunks.push({ type: 'del', oldLine: prefix + i + 1, text: aMid[i] });
  }
  for (let j = 0; j < Math.min(bMid.length, Math.floor(maxOps / 2)); j++) {
    hunks.push({ type: 'add', newLine: prefix + j + 1, text: bMid[j] });
  }
  return { identical: false, added: bMid.length, removed: aMid.length, hunks, truncated: aMid.length + bMid.length > maxOps };
}

async function showHistorySnapshotDiff(snap, snapIndex) {
  if (!el.historyDiffView) return;
  state.historyDiffSnapIdx = snapIndex;
  const curMd = el.markdownEditor?.value || '';
  el.historyDiffView.classList.remove('hidden');
  let diffRes;
  if (curMd.length < 60000 && (snap.md || '').length < 60000) {
    diffRes = computeSyncLineDiffPreview(snap.md || '', curMd, 140);
  } else {
    el.historyDiffView.innerHTML = `<div class="history-diff-head"><span>Comparando: ${escapeHtml(snap.label)} → Actual</span><button type="button" class="btn-icon-sm" id="btnCloseHistoryDiff">✕</button></div><div class="history-diff-body"><div class="diff-line diff-line-eq">Calculando diferencias...</div></div>`;
    diffRes = (await postWorkerTask('diff', { oldText: snap.md || '', newText: curMd, maxOps: 140 })) || computeSyncLineDiffPreview(snap.md || '', curMd, 140);
  }
  if (state.historyDiffSnapIdx !== snapIndex) return;
  const summaryHtml = diffRes.identical
    ? '<div class="diff-line diff-line-eq">✓ Sin diferencias respecto al documento actual.</div>'
    : diffRes.hunks
        .map((h) => {
          const cls = h.type === 'add' ? 'diff-line-add' : h.type === 'del' ? 'diff-line-del' : 'diff-line-eq';
          const pfx = h.type === 'add' ? `+L${h.newLine}` : h.type === 'del' ? `-L${h.oldLine}` : ` L${h.newLine}`;
          return `<div class="diff-line ${cls}">${escapeHtml(`${pfx}: ${h.text}`)}</div>`;
        })
        .join('') + (diffRes.truncated ? '<div class="diff-line diff-line-eq">... (vista resumida)</div>' : '');
  const badge = diffRes.identical ? 'Idéntico' : `+${diffRes.added} / -${diffRes.removed}`;
  el.historyDiffView.innerHTML = `<div class="history-diff-head"><span>🔍 ${escapeHtml(snap.label)} (${badge})</span><button type="button" class="btn-icon-sm" id="btnCloseHistoryDiff">✕</button></div><div class="history-diff-body">${summaryHtml}</div>`;
  el.historyDiffView.querySelector('#btnCloseHistoryDiff')?.addEventListener('click', () => {
    state.historyDiffSnapIdx = -1;
    el.historyDiffView?.classList.add('hidden');
  });
}

function renderHistorySidePane() {
  if (!el.historyPaneList) return;
  const list = state.docSnapshots[state.activeTabId] || [];
  if (el.historyPaneCount) {
    el.historyPaneCount.textContent = `${list.length} versión${list.length === 1 ? '' : 'es'}`;
  }
  el.historyPaneList.innerHTML = '';
  if (!list.length) {
    el.historyPaneList.innerHTML =
      '<div class="muted-text" style="padding:10px;">Guarda un punto de restauración o edita el documento para registrar versiones locales en IndexedDB.</div>';
    return;
  }
  list.forEach((snap, sIdx) => {
    const card = document.createElement('div');
    card.className = 'style-pane-card';
    card.innerHTML = `
      <div class="style-pane-card-head">
        <strong>🕘 ${escapeHtml(snap.label)}</strong>
      </div>
      <div class="muted-text" style="font-size:11px;margin:2px 0 6px;">${Math.round((snap.md?.length || 0) / 1024)} KB · ${computeLineOffsetsFast(snap.md || '').length} líneas</div>
      <div class="style-pane-card-actions">
        <button type="button" class="r-btn-sm r-btn-accent" data-snap-restore="1">Restaurar</button>
        <button type="button" class="r-btn-sm" data-snap-diff="1">🔍 Comparar</button>
      </div>`;
    card.querySelector('[data-snap-restore]')?.addEventListener('click', () => {
      saveManualSnapshot('Antes de restaurar');
      el.markdownEditor.value = snap.md;
      updateEditorAndPreview({ immediateHistory: true });
      showToast(`Versión restaurada: ${snap.label}`, 'success', 2200);
    });
    card.querySelector('[data-snap-diff]')?.addEventListener('click', () => {
      showHistorySnapshotDiff(snap, sIdx);
    });
    el.historyPaneList.appendChild(card);
  });
}

/* ==========================================================================
   IndexedDB Auto-Save & Crash Recovery (Tabs, MediaStore, Snapshots)
   ========================================================================== */

let _idbPromise = null;
let _idbSaveTimer = null;

function openDocxMdDb() {
  if (_idbPromise) return _idbPromise;
  if (typeof indexedDB === 'undefined') return Promise.resolve(null);
  _idbPromise = new Promise((resolve) => {
    try {
      const req = indexedDB.open('DocxMDStudioDB', 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains('workspace')) {
          db.createObjectStore('workspace');
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
  return _idbPromise;
}

function scheduleIndexedDbAutosave() {
  clearTimeout(_idbSaveTimer);
  _idbSaveTimer = setTimeout(async () => {
    const db = await openDocxMdDb();
    if (!db) return;
    try {
      snapshotActiveTab();
      const serialTabs = state.tabs.map((t) => ({
        id: t.id,
        docName: t.docName,
        markdown: t.markdown,
        docFont: t.docFont,
        docFontSizePt: t.docFontSizePt,
        pageLayout: t.pageLayout,
        stylesRegistry: t.stylesRegistry,
        mediaStore: Object.fromEntries(
          Object.entries(t.mediaStore || {}).map(([k, v]) => [k, { ext: v.ext, dataUrl: v.dataUrl }])
        ),
      }));
      const payload = {
        savedAt: Date.now(),
        activeTabId: state.activeTabId,
        tabCounter: state.tabCounter,
        tabs: serialTabs,
        docSnapshots: state.docSnapshots,
      };
      const tx = db.transaction('workspace', 'readwrite');
      tx.objectStore('workspace').put(payload, 'latest');
    } catch {}
  }, 1500);
}

async function restoreWorkspaceFromIndexedDb() {
  const db = await openDocxMdDb();
  if (!db) return false;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction('workspace', 'readonly');
      const req = tx.objectStore('workspace').get('latest');
      req.onsuccess = () => {
        const data = req.result;
        if (!data || !Array.isArray(data.tabs) || !data.tabs.length) {
          resolve(false);
          return;
        }
        state.tabCounter = Number(data.tabCounter) || data.tabs.length + 1;
        state.docSnapshots = data.docSnapshots || {};
        state.tabs = data.tabs.map((t) => {
          const media = {};
          for (const [k, v] of Object.entries(t.mediaStore || {})) {
            let bytes = null;
            if (v?.dataUrl && v.dataUrl.includes('base64,')) {
              try {
                const bin = atob(v.dataUrl.split('base64,')[1]);
                bytes = new Uint8Array(bin.length);
                for (let b = 0; b < bin.length; b++) bytes[b] = bin.charCodeAt(b);
              } catch {}
            }
            media[k] = { bytes: bytes || new Uint8Array(), ext: v?.ext || 'png', dataUrl: v?.dataUrl || '' };
          }
          return createTabData({
            docName: t.docName,
            markdown: t.markdown,
            mediaStore: media,
            stylesRegistry: t.stylesRegistry || cloneDefaultStylesRegistry(),
            docFont: t.docFont || 'Calibri',
            docFontSizePt: t.docFontSizePt || 11,
            pageLayout: t.pageLayout || null,
          });
        });
        const target = state.tabs[0];
        restoreTabToWorkspace(target);
        renderDocTabs();
        resolve(true);
      };
      req.onerror = () => resolve(false);
    } catch {
      resolve(false);
    }
  });
}

function insertSpecialBlockTool(tool) {
  const md = el.markdownEditor?.value || '';
  if (tool === 'toc') {
    insertMarkdownSnippetAtActiveCursor('\n[TOC]\n', { mode: 'block' });
    showToast('Tabla de contenidos [TOC] insertada', 'success', 1800);
  } else if (tool === 'pagebreak') {
    insertMarkdownSnippetAtActiveCursor('\n___\n', { mode: 'block' });
    showToast('Salto de página (___) insertado', 'success', 1800);
  } else if (tool === 'sectionbreak') {
    insertMarkdownSnippetAtActiveCursor('\n***\n', { mode: 'block' });
    showToast('Salto de sección Word (***) insertado. Ajusta su disposición desde la barra inferior en Hoja Word.', 'success', 2600);
  } else if (tool === 'codeblock') {
    insertMarkdownSnippetAtActiveCursor('\n```js\n// Código fuente aquí\n```\n', { mode: 'block' });
  } else if (tool === 'footnote') {
    const existingNums = Array.from(md.matchAll(/\[\^(\d+)\]:/g)).map((m) => Number(m[1]) || 0);
    const nextId = existingNums.length ? Math.max(...existingNums) + 1 : 1;
    const noteText = window.prompt(`Texto para la nota al pie [^${nextId}]:`, 'Referencia o aclaración adicional.');
    if (noteText === null) return;
    insertMarkdownSnippetAtActiveCursor(`[^${nextId}]`, { mode: 'inline' });
    el.markdownEditor.value = `${(el.markdownEditor.value || '').trimEnd()}\n\n[^${nextId}]: ${noteText.trim() || 'Nota al pie.'}\n`;
    updateEditorAndPreview({ immediateHistory: true });
    showToast(`Nota al pie [^${nextId}] añadida`, 'success', 2000);
  } else if (tool === 'comment') {
    const author = window.prompt('Autor del comentario:', 'Revisor') || 'Revisor';
    const text = window.prompt('Texto del comentario de revisión:', 'Revisar redacción y formato.');
    if (!text || !text.trim()) return;
    const dateStr = new Date().toISOString().slice(0, 10);
    insertMarkdownSnippetAtActiveCursor(`\n<!-- comment: ${author.trim()} | ${dateStr} | ${text.trim().replace(/-->/g, '')} -->\n`, { mode: 'block' });
    setSidePaneTab('comments');
    setStylesPaneOpen(true);
    showToast('Comentario de revisión insertado', 'success', 2000);
  }
}

function renderOutlineSidePane(md) {
  if (!el.outlinePaneList) return;
  const normalized = (md || '').replace(/\r\n/g, '\n');
  let headings;
  let totalLinesCount;
  if (normalized === state.cachedNormalizedMd && Array.isArray(state.lastOutlineHeadings)) {
    headings = state.lastOutlineHeadings;
    totalLinesCount = state.lineCount || 1;
  } else {
    const lines = normalized.split('\n');
    totalLinesCount = lines.length;
    headings = [];
    let inFence = false;
    let offset = 0;

    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i];
      const tr = ln.trim();
      if (/^(```|~~~)/.test(tr)) {
        inFence = !inFence;
      } else if (!inFence) {
        const hm = tr.match(/^(#{1,4})\s+(.+)$/);
        if (hm) {
          const { text, styleKey } = parseStyleAttr(hm[2]);
          const lvl = styleKey === 'Titulo' ? 0 : hm[1].length;
          headings.push({ line: i, pos: offset, lvl, text });
        }
      }
      offset += ln.length + 1;
    }
  }

  if (el.outlineHeadingCount) {
    el.outlineHeadingCount.textContent = `${headings.length} título${headings.length === 1 ? '' : 's'}`;
  }

  el.outlinePaneList.innerHTML = '';
  if (!headings.length) {
    el.outlinePaneList.innerHTML = '<div class="muted-text" style="padding:10px;">Sin títulos (# Título) en este documento.</div>';
    return;
  }

  for (const h of headings) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `outline-item outline-lvl-${h.lvl}`;
    btn.textContent = h.text;
    btn.title = `Ir a línea ${h.line + 1}`;
    btn.addEventListener('click', () => {
      // Uncollapse if hidden and scroll both Word preview and Markdown editor to heading
      if (state.collapsedHeadings.has(h.line)) {
        state.collapsedHeadings.delete(h.line);
        updateEditorAndPreview({ skipHistory: true });
      }
      const wordBlock = el.wordPreview?.querySelector(`.word-block[data-block-end="${h.line}"], .word-editable-text[data-line-start="${h.line}"]`);
      wordBlock?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      if (el.markdownEditor) {
        el.markdownEditor.focus();
        el.markdownEditor.setSelectionRange(h.pos, h.pos);
        const totalLines = Math.max(1, totalLinesCount);
        if (el.markdownEditor.scrollHeight > el.markdownEditor.clientHeight) {
          el.markdownEditor.scrollTop = Math.max(0, (h.line / totalLines) * el.markdownEditor.scrollHeight - 40);
        }
      }
    });
    el.outlinePaneList.appendChild(btn);
  }
}

/* ==========================================================================
   Multi-Document Tabs Manager
   ========================================================================== */

function createTabData({
  docName = 'sin_titulo',
  markdown = '',
  mediaStore = {},
  preservedDrawings = {},
  stylesRegistry = null,
  lastConvertedDownload = null,
  docFont = 'Calibri',
  docFontSizePt = 11,
  pageLayout = null,
} = {}) {
  return {
    id: `tab-${state.tabCounter++}`,
    docName,
    markdown,
    mediaStore,
    preservedDrawings,
    stylesRegistry: stylesRegistry ? stylesRegistry.map((s) => ({ ...s })) : cloneDefaultStylesRegistry(),
    collapsedHeadings: new Set(),
    history: [{ keyframe: markdown, selStart: 0, selEnd: 0, typing: false }],
    historyIndex: 0,
    lastConvertedDownload,
    docFont,
    docFontSizePt,
    pageLayout: pageLayout ? { ...pageLayout } : { size: 'A4', orientation: 'portrait', margins: 'normal', columns: 1 },
    sectionLayouts: {},
    dirty: false,
  };
}

function snapshotActiveTab() {
  const tab = state.tabs.find((t) => t.id === state.activeTabId);
  if (!tab) return;
  tab.docName = state.docName;
  tab.markdown = el.markdownEditor?.value || '';
  tab.mediaStore = state.mediaStore;
  tab.preservedDrawings = state.preservedDrawings;
  tab.stylesRegistry = state.stylesRegistry;
  tab.collapsedHeadings = new Set(state.collapsedHeadings);
  tab.history = state.history;
  tab.historyIndex = state.historyIndex;
  tab.lastConvertedDownload = state.lastConvertedDownload;
  tab.docFont = state.docFont;
  tab.docFontSizePt = state.docFontSizePt;
  tab.pageLayout = state.pageLayout ? { ...state.pageLayout } : { size: 'A4', orientation: 'portrait', margins: 'normal', columns: 1 };
  tab.sectionLayouts = state.sectionLayouts ? JSON.parse(JSON.stringify(state.sectionLayouts)) : {};
  tab.dirty = state.historyIndex > 0;
}

function restoreTabToWorkspace(tab) {
  if (!tab) return;
  state.activeTabId = tab.id;
  state.docName = tab.docName;
  state.mediaStore = tab.mediaStore || {};
  state.preservedDrawings = tab.preservedDrawings || {};
  state.stylesRegistry = tab.stylesRegistry || cloneDefaultStylesRegistry();
  state.collapsedHeadings = tab.collapsedHeadings || new Set();
  state.history = tab.history?.length ? tab.history : [{ keyframe: tab.markdown || '', selStart: 0, selEnd: 0, typing: false }];
  state.historyIndex = Math.max(0, Math.min(tab.historyIndex ?? 0, state.history.length - 1));
  state.lastConvertedDownload = tab.lastConvertedDownload || null;
  state.docFont = tab.docFont || 'Calibri';
  state.docFontSizePt = tab.docFontSizePt || 11;
  state.pageLayout = tab.pageLayout ? { ...tab.pageLayout } : { size: 'A4', orientation: 'portrait', margins: 'normal', columns: 1 };
  state.sectionLayouts = tab.sectionLayouts ? JSON.parse(JSON.stringify(tab.sectionLayouts)) : {};
  state.activeSectionIdx = 0;
  state.activeWordLineRange = null;
  state.activeEqRange = null;
  state.savedWordRange = null;

  if (el.docNameBadge) el.docNameBadge.textContent = state.docName;
  if (el.markdownEditor) el.markdownEditor.value = tab.markdown || '';
  if (el.btnDownloadConverted) {
    if (state.lastConvertedDownload) {
      el.btnDownloadConverted.textContent = `⬇ Descargar ${state.lastConvertedDownload.filename}`;
      el.btnDownloadConverted.classList.remove('hidden');
    } else {
      el.btnDownloadConverted.classList.add('hidden');
    }
  }
  applyDocumentBaseTypography(state.docFont, state.docFontSizePt);
  applyWordPageLayout();
  refreshAssetsDrawer();
  updateUndoRedoButtons();
  updateEditorAndPreview({ skipHistory: true });
}

function renderDocTabs() {
  if (!el.docTabsBar) return;
  el.docTabsBar.innerHTML = '';
  for (const tab of state.tabs) {
    const isActive = tab.id === state.activeTabId;
    const title = isActive ? state.docName : tab.docName;
    const isDirty = isActive ? state.historyIndex > 0 : tab.dirty;

    const tabEl = document.createElement('div');
    tabEl.className = `doc-tab${isActive ? ' active' : ''}`;
    tabEl.dataset.tabId = tab.id;
    tabEl.title = `${title} (clic derecho para opciones)`;

    const titleSpan = document.createElement('span');
    titleSpan.className = 'doc-tab-title';
    titleSpan.textContent = title || 'sin_titulo';
    tabEl.appendChild(titleSpan);

    if (isDirty) {
      const dot = document.createElement('span');
      dot.className = 'doc-tab-dirty';
      dot.textContent = '●';
      tabEl.appendChild(dot);
    }

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'doc-tab-close';
    closeBtn.textContent = '✕';
    closeBtn.title = 'Cerrar pestaña';
    closeBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      closeTab(tab.id);
    });
    tabEl.appendChild(closeBtn);

    tabEl.addEventListener('click', () => {
      if (tab.id !== state.activeTabId) switchToTab(tab.id);
    });
    el.docTabsBar.appendChild(tabEl);
  }
  updateTabsScrollButtons();
}

function updateTabsScrollButtons() {
  if (!el.docTabsBar) return;
  const hasOverflow = el.docTabsBar.scrollWidth > el.docTabsBar.clientWidth + 2;
  el.btnTabsScrollLeft?.classList.toggle('hidden', !hasOverflow);
  el.btnTabsScrollRight?.classList.toggle('hidden', !hasOverflow);
}

function switchToTab(tabId) {
  if (tabId === state.activeTabId) return;
  snapshotActiveTab();
  const next = state.tabs.find((t) => t.id === tabId);
  if (next) restoreTabToWorkspace(next);
}

function openDocumentInNewOrCurrentTab(opts) {
  const curTab = state.tabs.find((t) => t.id === state.activeTabId);
  const canReuseEmpty =
    curTab &&
    state.historyIndex <= 0 &&
    !(el.markdownEditor?.value || '').trim();

  if (canReuseEmpty) {
    curTab.docName = opts.docName || 'documento';
    curTab.markdown = opts.markdown || '';
    curTab.mediaStore = opts.mediaStore || {};
    curTab.preservedDrawings = opts.preservedDrawings || {};
    curTab.stylesRegistry = opts.stylesRegistry || cloneDefaultStylesRegistry();
    curTab.lastConvertedDownload = opts.lastConvertedDownload || null;
    curTab.docFont = opts.docFont || 'Calibri';
    curTab.docFontSizePt = opts.docFontSizePt || 11;
    curTab.history = [{ md: curTab.markdown, selStart: 0, selEnd: 0, typing: false }];
    curTab.historyIndex = 0;
    restoreTabToWorkspace(curTab);
    return;
  }

  snapshotActiveTab();
  const newTab = createTabData(opts);
  state.tabs.push(newTab);
  restoreTabToWorkspace(newTab);
}

function closeTab(tabId) {
  const idx = state.tabs.findIndex((t) => t.id === tabId);
  if (idx === -1) return;
  state.tabs.splice(idx, 1);
  if (state.tabs.length === 0) {
    const fresh = createTabData({ docName: 'nuevo_documento', markdown: '' });
    state.tabs.push(fresh);
    restoreTabToWorkspace(fresh);
    return;
  }
  if (tabId === state.activeTabId) {
    const next = state.tabs[Math.max(0, idx - 1)];
    restoreTabToWorkspace(next);
  } else {
    renderDocTabs();
  }
}

function setWordTableColumnAlignment(tableWrap, colIdx, align) {
  if (!tableWrap || !Number.isFinite(colIdx)) return;
  syncWordTableToMarkdown(tableWrap);
  const tStart = Number(tableWrap.dataset.lineStart);
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  const sepLine = lines[tStart + 1];
  if (!sepLine) return;
  const cols = sepLine
    .replace(/^\|/, '')
    .replace(/\|$/, '')
    .split('|')
    .map((s) => s.trim() || '---');
  if (colIdx < 0 || colIdx >= cols.length) return;
  cols[colIdx] = align === 'center' ? ':---:' : align === 'right' ? '---:' : ':---';
  lines[tStart + 1] = `| ${cols.join(' | ')} |`;
  el.markdownEditor.value = lines.join('\n');
  updateEditorAndPreview({ immediateHistory: true });
}

function setMarkdownImageWidth(lineIdx, kind, newWidthPx) {
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  if (lineIdx < 0 || lineIdx >= lines.length) return;
  if (kind === 'img') {
    const ln = lines[lineIdx];
    const m = ln.match(/^!\[([^\]]*)\]\(([^)]+)\)(\s+\{\.[A-Za-z0-9_-]+\})?$/);
    if (!m) return;
    const rawAlt = m[1] || 'Imagen';
    const baseAlt = rawAlt.replace(/\|\d+(?:x\d+)?$/, '') || 'Imagen';
    const nextAlt = newWidthPx > 0 ? `${baseAlt}|${Math.round(newWidthPx)}` : baseAlt;
    lines[lineIdx] = `![${nextAlt}](${m[2]})${m[3] || ''}`;
  } else if (kind === 'svg') {
    let start = lineIdx;
    while (start > 0 && !/<svg\b/i.test(lines[start])) start--;
    const svgJoined = lines.slice(start, lineIdx + 1).join('\n');
    const updatedSvg = newWidthPx > 0
      ? svgJoined.replace(/(<svg\b[^>]*?)\swidth=["'][^"']*["']/i, `$1 width="${Math.round(newWidthPx)}"`)
      : svgJoined;
    const rep = updatedSvg.split('\n');
    lines.splice(start, lineIdx - start + 1, ...rep);
  }
  el.markdownEditor.value = lines.join('\n');
  updateEditorAndPreview({ immediateHistory: true });
}

function initScrollSync() {
  const previewScroll = el.wordPreview?.closest('.preview-scroll');
  const mdEl = el.markdownEditor;
  if (!previewScroll || !mdEl) return;

  let wordRaf = 0;
  let mdRaf = 0;

  previewScroll.addEventListener('scroll', () => {
    if (el.chkSyncScroll && !el.chkSyncScroll.checked) return;
    if (state.scrollSyncSource === 'markdown') return;
    if (wordRaf) return;
    wordRaf = requestAnimationFrame(() => {
      wordRaf = 0;
      state.scrollSyncSource = 'word';
      const containerTop = previewScroll.getBoundingClientRect().top + 8;
      const children = el.wordPreview.children;
      // Binary search first visible block inside #wordPreview
      let lo = 0;
      let hi = children.length - 1;
      let hitIdx = 0;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const rect = children[mid].getBoundingClientRect();
        if (rect.bottom < containerTop) {
          lo = mid + 1;
        } else {
          hitIdx = mid;
          hi = mid - 1;
        }
      }
      let topLine = 0;
      for (let k = hitIdx; k < children.length; k++) {
        const ch = children[k];
        if (ch.dataset.blockStart !== undefined && !ch.classList.contains('word-section-hidden')) {
          topLine = Number(ch.dataset.blockStart) || 0;
          break;
        }
      }
      const totalLines = Math.max(1, state.lineCount || 1);
      const maxScroll = Math.max(0, mdEl.scrollHeight - mdEl.clientHeight);
      mdEl.scrollTop = Math.min(maxScroll, (topLine / totalLines) * mdEl.scrollHeight);

      clearTimeout(state._scrollSyncTimer);
      state._scrollSyncTimer = setTimeout(() => { state.scrollSyncSource = null; }, 60);
    });
  }, { passive: true });

  mdEl.addEventListener('scroll', () => {
    if (el.chkSyncScroll && !el.chkSyncScroll.checked) return;
    if (state.scrollSyncSource === 'word') return;
    if (mdRaf) return;
    mdRaf = requestAnimationFrame(() => {
      mdRaf = 0;
      state.scrollSyncSource = 'markdown';
      const totalLines = Math.max(1, state.lineCount || 1);
      const approxLine = Math.floor((mdEl.scrollTop / Math.max(1, mdEl.scrollHeight)) * totalLines);
      const children = el.wordPreview.children;
      let lo = 0;
      let hi = children.length - 1;
      let targetBlk = null;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const ch = children[mid];
        const bs = ch.dataset.blockStart !== undefined ? Number(ch.dataset.blockStart) : null;
        if (bs === null) {
          lo = mid + 1;
        } else if (bs <= approxLine) {
          targetBlk = ch;
          lo = mid + 1;
        } else {
          hi = mid - 1;
        }
      }
      if (targetBlk) {
        const topDelta = targetBlk.getBoundingClientRect().top - previewScroll.getBoundingClientRect().top;
        previewScroll.scrollTop += topDelta - 12;
      }

      clearTimeout(state._scrollSyncTimer);
      state._scrollSyncTimer = setTimeout(() => { state.scrollSyncSource = null; }, 60);
    });
  }, { passive: true });
}

function selectElementContents(elTarget) {
  if (!elTarget) return;
  const range = document.createRange();
  range.selectNodeContents(elTarget);
  const sel = window.getSelection();
  sel?.removeAllRanges();
  sel?.addRange(range);
}

function applyTableLayoutMode(tableWrap, fitMode, customCols = null) {
  if (!tableWrap) return;
  const tbl = tableWrap.querySelector('.word-table');
  const colHandles = Array.from(tableWrap.querySelectorAll('.wt-col-handle'));
  const colCount = colHandles.length;
  const prev = getTableLayoutMeta(tableWrap);
  let nextCols = null;
  if (fitMode === 'fixed') {
    if (Array.isArray(customCols) && customCols.length === colCount) {
      nextCols = customCols.map((w) => Math.max(44, Math.round(w)));
    } else if (Array.isArray(prev.cols) && prev.cols.length === colCount) {
      nextCols = prev.cols;
    } else {
      nextCols = colHandles.map((th) => Math.max(54, Math.round(th.getBoundingClientRect().width || 120)));
    }
  }
  const nextLay = { fit: fitMode, cols: nextCols };
  tableWrap.dataset.tableLayout = JSON.stringify(nextLay);
  if (tbl) {
    tbl.classList.remove('wt-fit-window', 'wt-fit-content', 'wt-fit-fixed');
    tbl.classList.add(`wt-fit-${fitMode}`);
    const existingCg = tbl.querySelector('colgroup');
    if (existingCg) existingCg.remove();
    tbl.style.width = '';
    if (fitMode === 'fixed' && nextCols) {
      const totalPx = 24 + nextCols.reduce((a, b) => a + b, 0);
      tbl.style.width = `${totalPx}px`;
      const cg = document.createElement('colgroup');
      cg.innerHTML = `<col style="width:24px" />${nextCols.map((w) => `<col style="width:${w}px" />`).join('')}`;
      tbl.prepend(cg);
    }
  }
  tableWrap.querySelectorAll('[data-wt-fit]').forEach((b) => b.classList.toggle('active', b.dataset.wtFit === fitMode));

  // Sync <!-- table-layout: ... --> directive right before tStart in Markdown
  const tStart = Number(tableWrap.dataset.lineStart);
  if (Number.isFinite(tStart)) {
    const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
    const bStart = Number(tableWrap.dataset.blockStart ?? tStart);
    let layLineIdx = -1;
    for (let k = Math.max(0, bStart); k < tStart; k++) {
      if (/^<!--\s*table-layout:/i.test(lines[k]?.trim() || '')) {
        layLineIdx = k;
        break;
      }
    }
    const commentLine = serializeTableLayoutComment(nextLay);
    if (commentLine) {
      if (layLineIdx !== -1) lines[layLineIdx] = commentLine;
      else lines.splice(tStart, 0, commentLine);
    } else if (layLineIdx !== -1) {
      lines.splice(layLineIdx, 1);
    }
    el.markdownEditor.value = lines.join('\n');
    updateEditorAndPreview({ immediateHistory: true });
  }
}

function handleWordTableAction(tableWrap, action, { focusLastRowFirstCell = false, index = null } = {}) {
  if (!tableWrap) return;
  syncWordTableToMarkdown(tableWrap);
  const tStart = Number(tableWrap.dataset.lineStart);
  const tEnd = Number(tableWrap.dataset.lineEnd ?? tStart);
  const bStart = Number(tableWrap.dataset.blockStart ?? tStart);
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  const parseRow = (s) =>
    s
      .replace(/^\|/, '')
      .replace(/\|$/, '')
      .split(/(?<!\\)\|/)
      .map((c) => c.trim() || ' ');

  const header = parseRow(lines[tStart] || '| Col 1 |');
  const colCount = Math.max(1, header.length);
  const body = [];
  for (let r = tStart + 2; r <= tEnd; r++) {
    const row = parseRow(lines[r] || '');
    while (row.length < colCount) row.push(' ');
    body.push(row.slice(0, colCount));
  }

  const sel = state.tableSelection?.tableWrap === tableWrap ? state.tableSelection : null;
  const sepRaw = lines[tStart + 1] || '';
  const nextAligns = sepRaw
    .replace(/^\|/, '')
    .replace(/\|$/, '')
    .split('|')
    .map((c) => c.trim() || '---');
  while (nextAligns.length < colCount) nextAligns.push('---');

  const layMeta = getTableLayoutMeta(tableWrap);

  if (action === 'del-table') {
    clearTableCellSelection();
    lines.splice(bStart, tEnd - bStart + 1);
    el.markdownEditor.value = lines.join('\n').replace(/\n{3,}/g, '\n\n');
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Tabla eliminada', 'info', 1800);
    return;
  }

  if (action === 'clear-sel') {
    const selCells = getSelectedTableCells().filter((c) => tableWrap.contains(c));
    selCells.forEach((c) => { c.innerHTML = ''; });
    syncWordTableToMarkdown(tableWrap);
    clearTableCellSelection();
    recordHistorySnapshot({ immediate: true });
    return;
  }

  if (action === 'add-row') {
    body.push(Array(colCount).fill(' '));
  } else if (action === 'insert-row-at') {
    const idx = Math.max(0, Math.min(body.length, Number.isFinite(index) ? index : body.length));
    body.splice(idx, 0, Array(colCount).fill(' '));
  } else if (action === 'del-row') {
    if (body.length === 0) {
      showToast('La tabla debe mantener al menos una fila', 'info');
      return;
    }
    if (sel && sel.rows.size > 0) {
      const toDel = Array.from(sel.rows).sort((a, b) => b - a);
      toDel.forEach((r) => {
        if (r >= 1 && r - 1 < body.length) {
          body.splice(r - 1, 1);
        } else if (r === 0 && body.length > 0) {
          const promoted = body.shift();
          for (let c = 0; c < colCount; c++) header[c] = promoted[c] ?? ' ';
        }
      });
    } else {
      body.pop();
    }
  } else if (action === 'add-col') {
    header.push(`Col ${colCount + 1}`);
    body.forEach((r) => r.push(' '));
    nextAligns.push('---');
    if (layMeta.cols) layMeta.cols.push(120);
  } else if (action === 'insert-col-at') {
    const idx = Math.max(0, Math.min(colCount, Number.isFinite(index) ? index : colCount));
    header.splice(idx, 0, `Col ${idx + 1}`);
    body.forEach((r) => r.splice(idx, 0, ' '));
    nextAligns.splice(idx, 0, '---');
    if (layMeta.cols) layMeta.cols.splice(idx, 0, 120);
  } else if (action === 'del-col') {
    if (colCount <= 1) {
      showToast('La tabla debe tener al menos una columna', 'info');
      return;
    }
    if (sel && sel.cols.size > 0 && colCount - sel.cols.size >= 1) {
      const toDel = Array.from(sel.cols).sort((a, b) => b - a);
      toDel.forEach((c) => {
        header.splice(c, 1);
        body.forEach((r) => r.splice(c, 1));
        nextAligns.splice(c, 1);
        if (layMeta.cols) layMeta.cols.splice(c, 1);
      });
    } else {
      header.pop();
      body.forEach((r) => r.pop());
      nextAligns.pop();
      if (layMeta.cols) layMeta.cols.pop();
    }
  }

  const nextSep = `| ${nextAligns.slice(0, header.length).join(' | ')} |`;
  const nextTableLines = [
    `| ${header.join(' | ')} |`,
    nextSep,
    ...body.map((r) => `| ${r.join(' | ')} |`),
  ];

  // Update layout comment in-place if present
  for (let k = Math.max(0, bStart); k < tStart; k++) {
    if (/^<!--\s*table-layout:/i.test(lines[k]?.trim() || '')) {
      const cmt = serializeTableLayoutComment(layMeta);
      if (cmt) lines[k] = cmt;
      break;
    }
  }

  clearTableCellSelection();
  lines.splice(tStart, tEnd - tStart + 1, ...nextTableLines);
  el.markdownEditor.value = lines.join('\n');
  state.wordDirtyNeedsReindex = false;
  updateEditorAndPreview({ immediateHistory: true });

  if (focusLastRowFirstCell) {
    const newWrap = el.wordPreview?.querySelector(`.word-table-wrap[data-line-start="${tStart}"]`);
    const rows = newWrap?.querySelectorAll('tbody tr');
    const firstTd = rows?.[rows.length - 1]?.querySelector('td:not(.wt-row-handle)');
    if (firstTd) {
      firstTd.focus();
      selectElementContents(firstTd);
    }
  }
}

/* ==========================================================================
   Media & Shapes Assets Management
   ========================================================================== */

function refreshAssetsDrawer() {
  const mediaKeys = Object.keys(state.mediaStore);
  const shapeKeys = Object.keys(state.preservedDrawings);
  const total = mediaKeys.length + shapeKeys.length;
  el.assetsCount.textContent = String(total);
  el.assetsGrid.innerHTML = '';

  if (total === 0) {
    el.assetsGrid.innerHTML = '<span class="muted-text">No hay imágenes ni shapes cargados todavía. Pega una imagen con Ctrl+V o inserta un Shape SVG.</span>';
    return;
  }

  for (const key of mediaKeys) {
    const asset = state.mediaStore[key];
    const card = document.createElement('div');
    card.className = 'asset-card';
    card.title = `Insertar ${key} en el cursor`;
    card.innerHTML = `<img src="${escapeHtml(asset.dataUrl)}" alt="${escapeHtml(key)}" /><span>${escapeHtml(key)}</span>`;
    card.addEventListener('click', () => {
      insertMarkdownSnippetAtActiveCursor(`![${key}](${key}) {.Imagen}`, { mode: 'block' });
    });
    el.assetsGrid.appendChild(card);
  }

  for (const sKey of shapeKeys) {
    const sh = state.preservedDrawings[sKey];
    const card = document.createElement('div');
    card.className = 'asset-card';
    card.title = `Insertar ${sKey} en el cursor`;
    card.innerHTML = `${sh.svg}<span>${escapeHtml(sKey)}</span>`;
    card.addEventListener('click', () => {
      insertMarkdownSnippetAtActiveCursor(sh.svg, { mode: 'block' });
    });
    el.assetsGrid.appendChild(card);
  }
}

async function addImageFileToStore(fileOrBlob, preferredName = null) {
  const buf = await fileOrBlob.arrayBuffer();
  const bytes = new Uint8Array(buf);
  const extFromType = (fileOrBlob.type || '').split('/')[1]?.replace('svg+xml', 'svg').replace('jpeg', 'jpg');
  const extFromName = preferredName?.includes('.') ? preferredName.split('.').pop() : null;
  const ext = (extFromName || extFromType || 'png').toLowerCase();
  const base = preferredName
    ? preferredName.replace(/\.[^.]+$/, '').replace(/[^a-zA-Z0-9_-]/g, '_')
    : `imagen_${state.mediaCounter++}`;
  const key = `media/${base}.${ext}`;
  state.mediaStore[key] = {
    bytes,
    ext,
    dataUrl: readBytesToDataUrl(bytes, ext),
  };
  refreshAssetsDrawer();
  return key;
}

/* ==========================================================================
   File Opening (.docx / .md / .zip / image) & Exporting
   ========================================================================== */

function extractEmbeddedBase64ImagesFromMarkdown(md) {
  return (md || '').replace(/!\[([^\]]*)\]\((data:image\/([^;]+);base64,([^)\s]+))\)/gi, (full, alt, dataUrl, rawExt, b64) => {
    try {
      const ext = rawExt.toLowerCase().replace('jpeg', 'jpg').replace('svg+xml', 'svg');
      const binStr = atob(b64);
      const bytes = new Uint8Array(binStr.length);
      for (let i = 0; i < binStr.length; i++) bytes[i] = binStr.charCodeAt(i);
      const key = `media/emb_${state.mediaCounter++}.${ext}`;
      state.mediaStore[key] = { bytes, ext, dataUrl };
      return `![${alt}](${key})`;
    } catch {
      return full;
    }
  });
}

function setConvertedDownloadTarget(ext, filename) {
  state.lastConvertedDownload = { ext, filename };
  if (el.btnDownloadConverted) {
    el.btnDownloadConverted.textContent = `⬇ Descargar ${filename}`;
    el.btnDownloadConverted.title = `Descargar archivo convertido (${filename})`;
    el.btnDownloadConverted.classList.remove('hidden');
  }
}

let cachedPdfJs = null;
async function ensurePdfJsLoaded() {
  if (cachedPdfJs) return cachedPdfJs;
  const pdfjsLib = await import('https://cdn.jsdelivr.net/npm/pdfjs-dist@6.5.438/build/pdf.min.mjs');
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdn.jsdelivr.net/npm/pdfjs-dist@6.5.438/build/pdf.worker.min.mjs';
  cachedPdfJs = pdfjsLib;
  return pdfjsLib;
}

const PDF_MATH_SYMBOL_MAP = {
  '∑': '\\sum ',
  '∫': '\\int ',
  '∬': '\\iint ',
  '∮': '\\oint ',
  '∏': '\\prod ',
  '√': '\\sqrt',
  '∞': '\\infty',
  '≤': '\\le ',
  '≥': '\\ge ',
  '≠': '\\ne ',
  '≈': '\\approx ',
  '≡': '\\equiv ',
  '±': '\\pm ',
  '×': '\\times ',
  '÷': '\\div ',
  '→': '\\to ',
  '⇒': '\\Rightarrow ',
  '⇔': '\\Leftrightarrow ',
  '∈': '\\in ',
  '∉': '\\notin ',
  '∀': '\\forall ',
  '∃': '\\exists ',
  '∂': '\\partial ',
  '∇': '\\nabla ',
  'α': '\\alpha',
  'β': '\\beta',
  'γ': '\\gamma',
  'δ': '\\delta',
  'ε': '\\varepsilon',
  'θ': '\\theta',
  'λ': '\\lambda',
  'μ': '\\mu',
  'π': '\\pi',
  'ρ': '\\rho',
  'σ': '\\sigma',
  'φ': '\\varphi',
  'ω': '\\omega',
  'Δ': '\\Delta',
  'Ω': '\\Omega',
  'Σ': '\\Sigma',
  'Π': '\\Pi',
};

async function convertPdfFileToMarkdownAndMedia(file) {
  const pdfjsLib = await ensurePdfJsLoaded();
  const data = new Uint8Array(await file.arrayBuffer());
  const pdfDoc = await pdfjsLib.getDocument({ data }).promise;
  const numPages = pdfDoc.numPages || 1;
  const mediaStore = {};
  const pageDataList = [];
  const fontSizeCounts = new Map();

  for (let p = 1; p <= numPages; p++) {
    const page = await pdfDoc.getPage(p);
    const content = await page.getTextContent();
    const lines = [];
    let totalChars = 0;

    for (const item of content.items || []) {
      const str = item.str || '';
      if (!str.trim()) continue;
      totalChars += str.trim().length;
      const fontSz = Math.max(6, Math.round(Math.hypot(item.transform[0], item.transform[1]) || item.height || 11));
      fontSizeCounts.set(fontSz, (fontSizeCounts.get(fontSz) || 0) + str.length);
      const y = item.transform[5];
      const x = item.transform[4];
      const tol = Math.max(3, fontSz * 0.4);
      let line = lines.find((l) => Math.abs(l.y - y) <= tol);
      if (!line) {
        line = { y, fontSz, items: [] };
        lines.push(line);
      } else {
        line.fontSz = Math.max(line.fontSz, fontSz);
      }
      line.items.push({ x, w: item.width || str.length * fontSz * 0.5, str });
    }

    lines.sort((a, b) => b.y - a.y);
    pageDataList.push({ pageNum: p, page, lines, totalChars });
  }

  // Estimate dominant body font size across the PDF for heading detection
  let bodyFontSz = 11;
  let maxWeight = -1;
  for (const [sz, weight] of fontSizeCounts.entries()) {
    if (weight > maxWeight) {
      maxWeight = weight;
      bodyFontSz = sz;
    }
  }

  const mdSections = [];
  let imagePages = 0;

  for (const pd of pageDataList) {
    // If page looks scanned (no extractable text layer), rasterize page to PNG inside Word
    if (pd.totalChars < 20) {
      const viewport = pd.page.getViewport({ scale: 1.75 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      const ctx = canvas.getContext('2d');
      await pd.page.render({ canvasContext: ctx, viewport }).promise;
      const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
      if (blob) {
        const bytes = new Uint8Array(await blob.arrayBuffer());
        const key = `media/pdf_pag_${pd.pageNum}.png`;
        mediaStore[key] = {
          bytes,
          ext: 'png',
          dataUrl: readBytesToDataUrl(bytes, 'png'),
        };
        mdSections.push(`![Página ${pd.pageNum}](${key}) {.Imagen}`);
        imagePages++;
      }
      continue;
    }

    const pageLines = [];
    let prevY = null;
    for (const ln of pd.lines) {
      ln.items.sort((a, b) => a.x - b.x);
      let raw = '';
      let lastRight = null;
      for (const tok of ln.items) {
        if (lastRight !== null && tok.x - lastRight > Math.max(1.8, ln.fontSz * 0.2)) {
          raw += ' ';
        }
        raw += tok.str;
        lastRight = tok.x + tok.w;
      }
      raw = raw.replace(/[ \t]+/g, ' ').trim();
      if (!raw) continue;

      if (prevY !== null && prevY - ln.y > ln.fontSz * 1.45) {
        pageLines.push('');
      }
      prevY = ln.y;

      // Map standalone math Unicode symbols into TeX when present
      let mathHits = 0;
      let texified = '';
      for (const ch of raw) {
        if (PDF_MATH_SYMBOL_MAP[ch]) {
          mathHits++;
          texified += PDF_MATH_SYMBOL_MAP[ch];
        } else {
          texified += ch;
        }
      }
      if (mathHits > 0 && !raw.includes('$') && raw.length < 140) {
        pageLines.push(`$$\n${texified.trim()}\n$$`);
        pageLines.push('');
        continue;
      }

      const numMatch = raw.match(/^(\d+(?:\.\d+)*)[.)]?\s+(.+)$/);
      if (ln.fontSz >= bodyFontSz * 1.45 && raw.length <= 120) {
        pageLines.push(`# ${raw}`);
        pageLines.push('');
      } else if (ln.fontSz >= bodyFontSz * 1.24 && raw.length <= 130) {
        pageLines.push(`## ${raw}`);
        pageLines.push('');
      } else if (ln.fontSz >= bodyFontSz * 1.12 && numMatch && raw.length <= 120) {
        pageLines.push(`### ${raw}`);
        pageLines.push('');
      } else if (/^[•●▪‣–-]\s+/.test(raw)) {
        pageLines.push(`- ${raw.replace(/^[•●▪‣–-]\s+/, '')}`);
      } else {
        pageLines.push(raw);
      }
    }

    const joined = pageLines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
    if (joined) mdSections.push(joined);
  }

  return {
    markdown: mdSections.join('\n\n') || '# Documento PDF\n\n*(No se pudo extraer contenido)*',
    mediaStore,
    numPages,
    imagePages,
  };
}

async function handleOpenFile(file) {
  if (!file) return;
  const lower = file.name.toLowerCase();
  const baseName = file.name.replace(/\.[^.]+$/, '') || 'documento';

  try {
    if (lower.endsWith('.docx')) {
      const buf = await file.arrayBuffer();
      const res = await parseDocxToMarkdown(buf);
      const nextRegistry = cloneDefaultStylesRegistry();
      openDocumentInNewOrCurrentTab({
        docName: baseName,
        markdown: res.markdown,
        mediaStore: res.mediaStore,
        preservedDrawings: res.preservedDrawings,
        stylesRegistry: nextRegistry,
        docFont: res.docFont || 'Calibri',
        docFontSizePt: res.docFontSizePt || 11,
        pageLayout: res.pageLayout || null,
        lastConvertedDownload: { ext: 'md', filename: `${baseName}.md` },
      });
      state.sectionLayouts = res.sectionLayouts || {};
      state.activeSectionIdx = 0;
      mergeImportedStylesFromDocx(res.importedStyles || []);
      applyWordPageLayout();
      state.stylesFilter = 'active';
      setSidePaneTab('styles');
      setStylesPaneOpen(true);
      const imgCount = Object.keys(res.mediaStore).length;
      const shpCount = Object.keys(res.preservedDrawings).length;
      showToast(`Word convertido a Markdown (${baseName}.md · ${imgCount} img · ${shpCount} shapes). Panel de estilos activos abierto.`, 'success', 5200);
    } else if (lower.endsWith('.pdf')) {
      showToast(`Importando PDF (${file.name}) y generando Word...`, 'info', 3000);
      const pdfRes = await convertPdfFileToMarkdownAndMedia(file);
      const docxFilename = `${baseName}.docx`;
      openDocumentInNewOrCurrentTab({
        docName: baseName,
        markdown: pdfRes.markdown,
        mediaStore: pdfRes.mediaStore,
        preservedDrawings: {},
        lastConvertedDownload: { ext: 'docx', filename: docxFilename },
      });
      const docxBytes = await buildDocxFromMarkdown(el.markdownEditor.value, {
        mediaStore: state.mediaStore,
        preservedDrawings: state.preservedDrawings,
        styles: state.stylesRegistry,
        baseFontFamily: state.docFont,
        baseFontSizePt: state.docFontSizePt,
        pageLayout: state.pageLayout,
        sectionLayouts: state.sectionLayouts,
      });
      downloadBlob(
        docxBytes,
        docxFilename,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      const modeNote =
        pdfRes.imagePages > 0
          ? `${pdfRes.numPages} págs. (${pdfRes.imagePages} escaneadas como imagen)`
          : `${pdfRes.numPages} págs. convertidas`;
      showToast(`PDF importado y exportado a Word (${docxFilename}) · ${modeNote}`, 'success', 5200);
    } else if (lower.endsWith('.zip')) {
      const JSZip = window.JSZip;
      const zip = await JSZip.loadAsync(await file.arrayBuffer());
      const mdEntry = Object.values(zip.files).find((f) => !f.dir && /\.(md|markdown|txt)$/i.test(f.name));
      if (!mdEntry) throw new Error('El .zip no contiene ningún archivo .md');
      const mdText = await mdEntry.async('string');
      const mediaStore = {};
      for (const [path, f] of Object.entries(zip.files)) {
        if (!f.dir && /(^|\/)media\//i.test(path)) {
          const relKey = `media/${path.split(/media\//i).pop()}`;
          const bytes = await f.async('uint8array');
          const ext = relKey.split('.').pop() || 'png';
          mediaStore[relKey] = { bytes, ext, dataUrl: readBytesToDataUrl(bytes, ext) };
        }
      }
      state.mediaStore = mediaStore;
      parseHiddenStylesFromMarkdown(mdText);
      const cleanMd = extractEmbeddedBase64ImagesFromMarkdown(mdText);
      const docxFilename = `${baseName}.docx`;
      openDocumentInNewOrCurrentTab({
        docName: baseName,
        markdown: cleanMd,
        mediaStore: state.mediaStore,
        preservedDrawings: {},
        lastConvertedDownload: { ext: 'docx', filename: docxFilename },
      });

      const docxBytes = await buildDocxFromMarkdown(el.markdownEditor.value, {
        mediaStore: state.mediaStore,
        preservedDrawings: state.preservedDrawings,
        styles: state.stylesRegistry,
        baseFontFamily: state.docFont,
        baseFontSizePt: state.docFontSizePt,
        pageLayout: state.pageLayout,
        sectionLayouts: state.sectionLayouts,
      });
      downloadBlob(
        docxBytes,
        docxFilename,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      showToast(`Paquete convertido a Word (${docxFilename}) descargado`, 'success', 4800);
    } else if (file.type.startsWith('image/')) {
      const key = await addImageFileToStore(file, file.name);
      insertMarkdownSnippetAtActiveCursor(`![${file.name}](${key}) {.Imagen}`, { mode: 'block' });
      showToast(`Imagen insertada: ${key}`, 'success');
    } else {
      const txt = await file.text();
      state.mediaStore = {};
      parseHiddenStylesFromMarkdown(txt);
      const cleanMd = extractEmbeddedBase64ImagesFromMarkdown(txt);
      const docxFilename = `${baseName}.docx`;
      openDocumentInNewOrCurrentTab({
        docName: baseName,
        markdown: cleanMd,
        mediaStore: state.mediaStore,
        preservedDrawings: {},
        lastConvertedDownload: { ext: 'docx', filename: docxFilename },
      });

      const docxBytes = await buildDocxFromMarkdown(el.markdownEditor.value, {
        mediaStore: state.mediaStore,
        preservedDrawings: state.preservedDrawings,
        styles: state.stylesRegistry,
        baseFontFamily: state.docFont,
        baseFontSizePt: state.docFontSizePt,
        pageLayout: state.pageLayout,
        sectionLayouts: state.sectionLayouts,
      });
      downloadBlob(
        docxBytes,
        docxFilename,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      showToast(`Markdown convertido a Word (${docxFilename}) descargado`, 'success', 4800);
    }
  } catch (err) {
    console.error(err);
    showToast(`Error abriendo archivo: ${err.message}`, 'error', 6500);
  }
}

function buildHiddenStylesCssBlock(md) {
  const counts = scanActiveStylesInDocument(md || '') || {};
  const activeKeys = new Set(Object.keys(counts));
  const rules = [];
  for (const st of state.stylesRegistry) {
    if (st.kind === 'table' || st.kind === 'image') continue;
    if (!activeKeys.has(st.key) && st.isBuiltIn) continue;
    const hex = `#${String(st.color || '111827').replace('#', '').toLowerCase()}`;
    const ff = st.fontFamily || state.docFont || 'Calibri';
    const sz = st.sizePt || state.docFontSizePt || 11;
    const props = [`font-family: ${ff}`, `font-size: ${sz}pt`, `color: ${hex}`];
    if (st.bold !== undefined) props.push(`font-weight: ${st.bold ? 'bold' : 'normal'}`);
    if (st.italic !== undefined) props.push(`font-style: ${st.italic ? 'italic' : 'normal'}`);
    rules.push(`.${st.key} { ${props.join('; ')}; }`);
  }
  if (!rules.length) return '';
  return `<!-- hidden:\n${rules.join('\n')}\n-->`;
}

function upsertHiddenStylesBlock(md) {
  const raw = String(md || '').replace(/\r\n/g, '\n');
  const stripped = raw.replace(/\n*<!--\s*hidden:[\s\S]*?-->\s*$/i, '').trimEnd();
  const block = buildHiddenStylesCssBlock(stripped);
  if (!block) return stripped;
  return `${stripped}\n\n${block}\n`;
}

function syncHiddenStylesInMarkdownEditor() {
  if (!el.markdownEditor) return;
  const cur = el.markdownEditor.value || '';
  if (!cur.trim()) return;
  const next = upsertHiddenStylesBlock(cur);
  if (next !== cur) {
    const ss = el.markdownEditor.selectionStart;
    const se = el.markdownEditor.selectionEnd;
    el.markdownEditor.value = next;
    if (document.activeElement === el.markdownEditor && Number.isFinite(ss)) {
      el.markdownEditor.setSelectionRange(Math.min(ss, next.length), Math.min(se, next.length));
    }
  }
}

function parseHiddenStylesFromMarkdown(md) {
  const m = String(md || '').match(/<!--\s*hidden:\s*([\s\S]*?)-->/i);
  if (!m) return false;
  let changed = false;
  const cssText = m[1];
  const ruleRe = /\.([A-Za-z0-9_-]+)\s*\{([^}]+)\}/g;
  for (const rm of cssText.matchAll(ruleRe)) {
    const key = rm[1];
    const body = rm[2];
    const props = {};
    for (const decl of body.split(';')) {
      const col = decl.indexOf(':');
      if (col === -1) continue;
      props[decl.slice(0, col).trim().toLowerCase()] = decl.slice(col + 1).trim();
    }
    let st = state.stylesRegistry.find((s) => s.key === key);
    if (!st) {
      st = {
        key,
        wordStyleId: key.replace(/[^A-Za-z0-9]/g, ''),
        wordName: key.replace(/-/g, ' '),
        kind: 'paragraph',
        basedOn: 'Normal',
        color: '111827',
        sizePt: 11,
        isBuiltIn: false,
      };
      state.stylesRegistry.push(st);
    }
    if (props.color && /^#[0-9a-f]{3,6}$/i.test(props.color)) {
      st.color = props.color.replace('#', '').toUpperCase();
      changed = true;
    }
    if (props['font-family']) {
      st.fontFamily = props['font-family'].split(',')[0].replace(/['"]/g, '').trim();
      changed = true;
    }
    if (props['font-size']) {
      const pt = parseFloat(props['font-size']);
      if (Number.isFinite(pt) && pt >= 6 && pt <= 72) {
        st.sizePt = pt;
        changed = true;
      }
    }
    if (props['font-weight']) {
      st.bold = props['font-weight'] === 'bold' || Number(props['font-weight']) >= 600;
      changed = true;
    }
    if (props['font-style']) {
      st.italic = props['font-style'] === 'italic';
      changed = true;
    }
  }
  if (changed) syncDynamicStylesCss();
  return changed;
}

function buildCanonicalMarkdownExport(md) {
  let out = String(md || '').replace(/\r\n/g, '\n');
  // 1. Remove hidden style export blocks & non-standard HTML comments (style, table-layout, comment, columns, pagebreak)
  out = out
    .replace(/<!--\s*hidden:[\s\S]*?-->/gi, '')
    .replace(/<!--\s*(?:style|table-layout|comment|columns|pagebreak):?[^>]*-->/gi, '')
    .replace(/^(?:---pagebreak---|\\newpage|\[TOC\])\s*$/gim, '');
  // 2. Remove non-standard inline SVG vector blocks
  out = out.replace(/<svg\b[\s\S]*?<\/svg>/gi, '');
  // 3. Unwrap non-standard inline HTML formatting (<span style=...>, <u>, <sub>, <sup>) and normalize <br>
  out = out
    .replace(/<\/?(?:span(?:\s+style=["'][^"']*["'])?|u|sub|sup)>/gi, '')
    .replace(/<br\s*\/?>/gi, '  \n');
  // 4. Remove Word style & alignment suffix blocks ({.Normal-Rev}, {.Titulo}, {.align-center}, etc.)
  out = out.replace(/[ \t]+\{(?:\.[A-Za-z0-9_-]+(?:\s+\.[A-Za-z0-9_-]+)*)\}(?=\s*$)/gm, '');
  // 5. Normalize image width suffixes ![alt|320](src) -> ![alt](src)
  out = out.replace(/!\[([^\]]*?)\|\d+(?:x\d+)?\]\(([^)]+)\)/g, '![$1]($2)');
  // 6. Remove footnote definitions/references if non-basic or keep clean spacing
  out = out.replace(/\n{3,}/g, '\n\n').trim() + '\n';
  return out;
}

function buildStandaloneMarkdownWithEmbeddedMedia(md) {
  const withHidden = upsertHiddenStylesBlock(md || '');
  return withHidden.replace(/!\[([^\]]*)\]\(([^)]+)\)/g, (full, alt, src) => {
    const cleanSrc = src.trim();
    const asset = state.mediaStore[cleanSrc];
    if (!asset) return full;
    if (asset.ext === 'svg') {
      const svgText = new TextDecoder().decode(asset.bytes);
      return svgText;
    }
    return `![${alt}](${asset.dataUrl})`;
  });
}

/* ==========================================================================
   Interactive SVG Shapes Drawing Studio
   ========================================================================== */

const SVG_CONNECTABLE_TYPES = new Set(['rect', 'roundRect', 'ellipse', 'triangle']);

function ensureSvgItemId(it) {
  if (!it.id) it.id = `s${state.svgStudio.nextId++}`;
  else {
    const m = /^s(\d+)$/.exec(String(it.id));
    if (m) state.svgStudio.nextId = Math.max(state.svgStudio.nextId, parseInt(m[1], 10) + 1);
  }
  return it.id;
}

function getSvgStrokeDashArray(dashMode) {
  if (dashMode === 'dashed') return '7 5';
  if (dashMode === 'dotted') return '2 4';
  return '';
}

function parseSvgStrokeDashMode(dashStr) {
  const s = String(dashStr || '').trim();
  if (!s) return 'solid';
  const first = parseFloat(s.split(/[\s,]+/)[0]);
  return Number.isFinite(first) && first <= 3 ? 'dotted' : 'dashed';
}

function snapSvgCoord(val) {
  return el.shapeSnapGrid?.checked ? Math.round(val / 10) * 10 : val;
}

function simplifyStrokePoints(points, epsilon = 2.5) {
  if (!Array.isArray(points) || points.length <= 2) return points || [];
  const perpDist = (p, a, b) => {
    const dx = b[0] - a[0];
    const dy = b[1] - a[1];
    if (dx === 0 && dy === 0) return Math.hypot(p[0] - a[0], p[1] - a[1]);
    return Math.abs(dy * p[0] - dx * p[1] + b[0] * a[1] - b[1] * a[0]) / Math.hypot(dx, dy);
  };
  let maxDist = 0;
  let index = 0;
  const end = points.length - 1;
  for (let i = 1; i < end; i++) {
    const d = perpDist(points[i], points[0], points[end]);
    if (d > maxDist) {
      index = i;
      maxDist = d;
    }
  }
  if (maxDist > epsilon) {
    const left = simplifyStrokePoints(points.slice(0, index + 1), epsilon);
    const right = simplifyStrokePoints(points.slice(index), epsilon);
    return left.slice(0, -1).concat(right);
  }
  return [points[0], points[end]];
}

function getSvgItemBounds(it, pad = 0) {
  if (!it || it.type === 'raw') return null;
  if (it.type === 'text') {
    const fs = it.fontSize || 14;
    const w = Math.max(36, (it.text?.length || 4) * fs * 0.58);
    return { x1: it.x - 4 - pad, y1: it.y - fs - pad, x2: it.x + w + pad, y2: it.y + 6 + pad };
  }
  if (it.type === 'pen' || (it.type === 'triangle' && Array.isArray(it.points) && it.points.length >= 3)) {
    const pts = it.points || [];
    if (!pts.length) return null;
    const xs = pts.map((p) => p[0]);
    const ys = pts.map((p) => p[1]);
    return { x1: Math.min(...xs) - pad, y1: Math.min(...ys) - pad, x2: Math.max(...xs) + pad, y2: Math.max(...ys) + pad };
  }
  return {
    x1: Math.min(it.x1, it.x2) - pad,
    y1: Math.min(it.y1, it.y2) - pad,
    x2: Math.max(it.x1, it.x2) + pad,
    y2: Math.max(it.y1, it.y2) + pad,
  };
}

function getShapePorts(item) {
  if (!item || !SVG_CONNECTABLE_TYPES.has(item.type)) return [];
  const b = getSvgItemBounds(item, 0);
  if (!b) return [];
  const cx = (b.x1 + b.x2) / 2;
  const cy = (b.y1 + b.y2) / 2;
  return [
    { port: 'n', x: cx, y: b.y1 },
    { port: 'e', x: b.x2, y: cy },
    { port: 's', x: cx, y: b.y2 },
    { port: 'w', x: b.x1, y: cy },
  ];
}

function getShapePortCoords(item, port) {
  const ports = getShapePorts(item);
  return ports.find((p) => p.port === port) || ports[1] || null;
}

function findNearestConnectorPort(pt, excludeIds = new Set(), maxDist = 20) {
  let best = null;
  let bestDist = maxDist;
  for (const it of state.svgStudio.items) {
    if (!SVG_CONNECTABLE_TYPES.has(it.type) || excludeIds.has(it.id)) continue;
    for (const p of getShapePorts(it)) {
      const d = Math.hypot(pt.x - p.x, pt.y - p.y);
      if (d <= bestDist) {
        bestDist = d;
        best = { itemId: it.id, port: p.port, x: p.x, y: p.y };
      }
    }
  }
  return best;
}

function resolveSvgConnectors() {
  const byId = new Map(state.svgStudio.items.map((it) => [ensureSvgItemId(it), it]));
  for (const it of state.svgStudio.items) {
    if (it.type !== 'arrow' && it.type !== 'line') continue;
    if (it.fromId) {
      const src = byId.get(it.fromId);
      const pos = src ? getShapePortCoords(src, it.fromPort || 'e') : null;
      if (pos) {
        it.x1 = pos.x;
        it.y1 = pos.y;
      } else {
        delete it.fromId;
        delete it.fromPort;
      }
    }
    if (it.toId) {
      const dst = byId.get(it.toId);
      const pos = dst ? getShapePortCoords(dst, it.toPort || 'w') : null;
      if (pos) {
        it.x2 = pos.x;
        it.y2 = pos.y;
      } else {
        delete it.toId;
        delete it.toPort;
      }
    }
  }
}

function renderSvgItemMarkup(item, { selected = false } = {}) {
  if (item.type === 'raw') return item.html || '';

  const idAttr = item.id ? ` data-shape-id="${escapeHtml(item.id)}"` : '';
  const fillVal = item.noFill ? 'none' : item.fill || '#dbeafe';
  const lineMode = item.type === 'line' || item.type === 'arrow';
  const strokeVal = !lineMode && item.noStroke ? 'none' : item.stroke || '#1d4ed8';
  const sw = !lineMode && item.noStroke ? 0 : Math.max(1, item.strokeWidth || 2);
  const dashVal = !lineMode && item.noStroke ? '' : getSvgStrokeDashArray(item.strokeDash);
  const dashAttr = dashVal ? ` stroke-dasharray="${dashVal}"` : '';
  const selAttr = selected ? ' class="svg-sel-outline"' : '';
  const textColor = item.textColor || item.color || '#0f172a';
  const fontSize = Math.max(9, Math.min(36, parseInt(item.fontSize, 10) || (item.type === 'text' ? 14 : 13)));

  if (item.type === 'pen') {
    const pts = item.points || [];
    if (pts.length < 2) return '';
    const d = pts.map(([x, y], i) => `${i === 0 ? 'M' : 'L'}${Math.round(x)} ${Math.round(y)}`).join(' ');
    return `<path${idAttr} d="${d}" fill="none" stroke="${escapeHtml(strokeVal === 'none' ? '#1d4ed8' : strokeVal)}" stroke-width="${Math.max(1, sw)}"${dashAttr} stroke-linecap="round" stroke-linejoin="round"${selAttr}/>`;
  }

  if (item.type === 'text') {
    return `<text${idAttr} x="${Math.round(item.x)}" y="${Math.round(item.y)}" fill="${escapeHtml(textColor)}" font-family="Segoe UI, sans-serif" font-size="${fontSize}" font-weight="600"${selAttr}>${escapeHtml(item.text || '')}</text>`;
  }

  if (item.type === 'triangle' && Array.isArray(item.points) && item.points.length >= 3) {
    const b = getSvgItemBounds(item, 0);
    const ptsStr = item.points.map(([px, py]) => `${Math.round(px)},${Math.round(py)}`).join(' ');
    let polyMarkup = `<polygon${idAttr} data-shape-kind="triangle" points="${ptsStr}" fill="${escapeHtml(fillVal)}" stroke="${escapeHtml(strokeVal)}" stroke-width="${sw}"${dashAttr}${selAttr}/>`;
    if (item.label && b) {
      polyMarkup += `<text x="${Math.round((b.x1 + b.x2) / 2)}" y="${Math.round((b.y1 + b.y2) / 2)}" dominant-baseline="middle" text-anchor="middle" fill="${escapeHtml(textColor)}" font-family="Segoe UI, sans-serif" font-size="${fontSize}" font-weight="600">${escapeHtml(item.label)}</text>`;
    }
    return polyMarkup;
  }

  const x = Math.round(Math.min(item.x1, item.x2));
  const y = Math.round(Math.min(item.y1, item.y2));
  const w = Math.max(8, Math.round(Math.abs(item.x2 - item.x1)));
  const h = Math.max(8, Math.round(Math.abs(item.y2 - item.y1)));
  const cx = Math.round(x + w / 2);
  const cy = Math.round(y + h / 2);
  const connAttr = `${item.fromId ? ` data-from="${escapeHtml(item.fromId)}:${escapeHtml(item.fromPort || 'e')}"` : ''}${
    item.toId ? ` data-to="${escapeHtml(item.toId)}:${escapeHtml(item.toPort || 'w')}"` : ''
  }`;
  let markup = '';

  if (item.type === 'rect' || item.type === 'roundRect') {
    const r = Number.isFinite(item.radius) ? Math.max(0, Math.min(40, item.radius)) : item.type === 'roundRect' ? 10 : 0;
    const rxAttr = r > 0 ? ` rx="${r}" ry="${r}"` : '';
    markup = `<rect${idAttr} x="${x}" y="${y}" width="${w}" height="${h}"${rxAttr} fill="${escapeHtml(fillVal)}" stroke="${escapeHtml(strokeVal)}" stroke-width="${sw}"${dashAttr}${selAttr}/>`;
  } else if (item.type === 'ellipse') {
    markup = `<ellipse${idAttr} cx="${cx}" cy="${cy}" rx="${Math.round(w / 2)}" ry="${Math.round(h / 2)}" fill="${escapeHtml(fillVal)}" stroke="${escapeHtml(strokeVal)}" stroke-width="${sw}"${dashAttr}${selAttr}/>`;
  } else if (item.type === 'triangle') {
    markup = `<polygon${idAttr} data-shape-kind="triangle" points="${cx},${y} ${x + w},${y + h} ${x},${y + h}" fill="${escapeHtml(fillVal)}" stroke="${escapeHtml(strokeVal)}" stroke-width="${sw}"${dashAttr}${selAttr}/>`;
  } else if (item.type === 'line') {
    markup = `<line${idAttr}${connAttr} x1="${Math.round(item.x1)}" y1="${Math.round(item.y1)}" x2="${Math.round(item.x2)}" y2="${Math.round(item.y2)}" stroke="${escapeHtml(strokeVal)}" stroke-width="${sw}"${dashAttr} stroke-linecap="round"${selAttr}/>`;
  } else if (item.type === 'arrow') {
    const dx = item.x2 - item.x1;
    const dy = item.y2 - item.y1;
    const len = Math.max(12, Math.hypot(dx, dy));
    const ux = dx / len;
    const uy = dy / len;
    const headLen = Math.min(18, Math.max(10, sw * 4.2));
    const hx = item.x2 - ux * headLen;
    const hy = item.y2 - uy * headLen;
    const px = -uy * (headLen * 0.55);
    const py = ux * (headLen * 0.55);
    markup = `<line${idAttr}${connAttr} x1="${Math.round(item.x1)}" y1="${Math.round(item.y1)}" x2="${Math.round(hx)}" y2="${Math.round(hy)}" stroke="${escapeHtml(strokeVal)}" stroke-width="${sw}"${dashAttr} stroke-linecap="round"${selAttr}/><polygon data-arrow-head="1" points="${Math.round(item.x2)},${Math.round(item.y2)} ${Math.round(hx + px)},${Math.round(hy + py)} ${Math.round(hx - px)},${Math.round(hy - py)}" fill="${escapeHtml(strokeVal)}"/>`;
  }

  if (item.label && item.type !== 'line' && item.type !== 'arrow') {
    markup += `<text x="${cx}" y="${cy}" dominant-baseline="middle" text-anchor="middle" fill="${escapeHtml(textColor)}" font-family="Segoe UI, sans-serif" font-size="${fontSize}" font-weight="600">${escapeHtml(item.label)}</text>`;
  }
  return markup;
}

function buildShapeSvgFromModal({ forCanvas = false } = {}) {
  resolveSvgConnectors();
  const w = Math.max(160, Math.min(1400, parseInt(el.shapeWidth?.value, 10) || 680));
  const h = Math.max(120, Math.min(900, parseInt(el.shapeHeight?.value, 10) || 300));
  const selSet = new Set(state.svgStudio.selectedIds || []);
  const inner = state.svgStudio.items
    .map((it) => renderSvgItemMarkup(it, { selected: forCanvas && selSet.has(it.id) }))
    .join('');
  if (forCanvas) return inner;
  const r = Math.max(0, Math.min(40, parseInt(el.shapeRadius?.value, 10) || 0));
  const safeInner =
    inner ||
    `<rect x="3" y="3" width="${w - 6}" height="${h - 6}"${r > 0 ? ` rx="${r}" ry="${r}"` : ''} fill="${escapeHtml(el.shapeFill?.value || '#dbeafe')}" stroke="${escapeHtml(el.shapeStroke?.value || '#1d4ed8')}" stroke-width="2"/>`;
  return `<svg xmlns="http://www.w3.org/2000/svg" class="docx-shape" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">${safeInner}</svg>`;
}

function renderSvgCanvasOverlays(overlayState = {}) {
  const parts = [];
  const items = state.svgStudio.items;
  const selIds = state.svgStudio.selectedIds || [];
  const selItems = items.filter((it) => selIds.includes(it.id));

  // Selection outlines & resize/endpoint handles
  for (const it of selItems) {
    const b = getSvgItemBounds(it, 4);
    if (!b) continue;
    parts.push(
      `<rect x="${Math.round(b.x1)}" y="${Math.round(b.y1)}" width="${Math.max(4, Math.round(b.x2 - b.x1))}" height="${Math.max(4, Math.round(b.y2 - b.y1))}" fill="none" stroke="#2563eb" stroke-width="1" stroke-dasharray="4 3" pointer-events="none"/>`
    );
  }

  // Single-item corner resize or connector endpoint handles in select mode
  if (selItems.length === 1 && state.svgStudio.tool === 'select') {
    const single = selItems[0];
    if (single.type === 'line' || single.type === 'arrow') {
      parts.push(
        `<circle class="svg-resize-handle" data-handle="ep1" data-item-id="${escapeHtml(single.id)}" cx="${Math.round(single.x1)}" cy="${Math.round(single.y1)}" r="5"/>`
      );
      parts.push(
        `<circle class="svg-resize-handle" data-handle="ep2" data-item-id="${escapeHtml(single.id)}" cx="${Math.round(single.x2)}" cy="${Math.round(single.y2)}" r="5"/>`
      );
    } else if (SVG_CONNECTABLE_TYPES.has(single.type) && !Array.isArray(single.points)) {
      const b = getSvgItemBounds(single, 0);
      if (b) {
        const corners = [
          ['nw', b.x1, b.y1],
          ['ne', b.x2, b.y1],
          ['sw', b.x1, b.y2],
          ['se', b.x2, b.y2],
        ];
        for (const [corner, hx, hy] of corners) {
          parts.push(
            `<rect class="svg-resize-handle" data-handle="${corner}" data-item-id="${escapeHtml(single.id)}" x="${Math.round(hx - 4)}" y="${Math.round(hy - 4)}" width="8" height="8" rx="1"/>`
          );
        }
      }
    }
  }

  // Connector ports (visible when drawing arrow/line or dragging a connector endpoint)
  const showPorts = state.svgStudio.tool === 'arrow' || state.svgStudio.tool === 'line' || overlayState.showPorts;
  if (showPorts) {
    const hot = overlayState.hotPort;
    for (const it of items) {
      if (!SVG_CONNECTABLE_TYPES.has(it.type)) continue;
      for (const p of getShapePorts(it)) {
        const isHot = hot && hot.itemId === it.id && hot.port === p.port;
        parts.push(
          `<circle class="svg-port-dot${isHot ? ' hot' : ''}" data-port-item="${escapeHtml(it.id)}" data-port-name="${p.port}" cx="${Math.round(p.x)}" cy="${Math.round(p.y)}" r="${isHot ? 6 : 4}"/>`
        );
      }
    }
  }

  // Vertex handles for freehand strokes (pen) & converted triangles in vertices mode
  if (state.svgStudio.tool === 'vertices') {
    const target = selItems.find((it) => it.type === 'pen' || it.type === 'triangle') || items.find((it) => it.type === 'pen');
    if (target) {
      const pts = Array.isArray(target.points)
        ? target.points
        : target.type === 'triangle'
          ? [
              [(Math.min(target.x1, target.x2) + Math.max(target.x1, target.x2)) / 2, Math.min(target.y1, target.y2)],
              [Math.max(target.x1, target.x2), Math.max(target.y1, target.y2)],
              [Math.min(target.x1, target.x2), Math.max(target.y1, target.y2)],
            ]
          : [];
      for (let i = 0; i < pts.length - 1; i++) {
        const mx = (pts[i][0] + pts[i + 1][0]) / 2;
        const my = (pts[i][1] + pts[i + 1][1]) / 2;
        parts.push(
          `<circle class="svg-mid-handle" data-mid-item="${escapeHtml(target.id)}" data-mid-after="${i}" cx="${Math.round(mx)}" cy="${Math.round(my)}" r="3.5" title="Clic para añadir vértice"/>`
        );
      }
      if (target.type === 'triangle' && pts.length >= 3) {
        const mx = (pts[pts.length - 1][0] + pts[0][0]) / 2;
        const my = (pts[pts.length - 1][1] + pts[0][1]) / 2;
        parts.push(
          `<circle class="svg-mid-handle" data-mid-item="${escapeHtml(target.id)}" data-mid-after="${pts.length - 1}" cx="${Math.round(mx)}" cy="${Math.round(my)}" r="3.5" title="Clic para añadir vértice"/>`
        );
      }
      for (let i = 0; i < pts.length; i++) {
        parts.push(
          `<circle class="svg-vertex-handle" data-vtx-item="${escapeHtml(target.id)}" data-vtx-idx="${i}" cx="${Math.round(pts[i][0])}" cy="${Math.round(pts[i][1])}" r="5" title="Arrastrar o Alt+Clic para borrar"/>`
        );
      }
    }
  }

  // Rubber-band marquee box
  if (overlayState.marquee) {
    const { x1, y1, x2, y2 } = overlayState.marquee;
    const rx = Math.round(Math.min(x1, x2));
    const ry = Math.round(Math.min(y1, y2));
    const rw = Math.round(Math.abs(x2 - x1));
    const rh = Math.round(Math.abs(y2 - y1));
    parts.push(
      `<rect x="${rx}" y="${ry}" width="${rw}" height="${rh}" fill="rgba(59,130,246,0.12)" stroke="#3b82f6" stroke-width="1.2" stroke-dasharray="4 3" pointer-events="none"/>`
    );
  }

  return parts.join('');
}

function updateSvgSelectionInfo() {
  if (!el.svgSelectionInfo) return;
  const ids = state.svgStudio.selectedIds || [];
  if (ids.length === 0) {
    el.svgSelectionInfo.textContent =
      state.svgStudio.tool === 'vertices'
        ? 'Modo vértices: clic en un trazo libre (Alt+Clic borra vértice)'
        : 'Arrastra para dibujar · Selecc. soporta Shift+Clic y marco múltiple';
  } else if (ids.length === 1) {
    const it = state.svgStudio.items.find((x) => x.id === ids[0]);
    const labelMap = {
      rect: 'Rectángulo',
      roundRect: 'Rectángulo redondeado',
      ellipse: 'Elipse',
      triangle: 'Triángulo',
      arrow: 'Conector flecha',
      line: 'Línea / conector',
      pen: 'Trazo libre',
      text: 'Texto',
      raw: 'SVG externo',
    };
    el.svgSelectionInfo.textContent = `1 seleccionado: ${labelMap[it?.type] || it?.type || 'objeto'}`;
  } else {
    el.svgSelectionInfo.textContent = `${ids.length} objetos seleccionados`;
  }
}

function syncPropsFromSvgSelection() {
  const ids = state.svgStudio.selectedIds || [];
  if (!ids.length) return;
  const sel = state.svgStudio.items.find((x) => x.id === ids[ids.length - 1]);
  if (!sel) return;
  if (el.shapeFill && sel.fill && sel.fill !== 'none') el.shapeFill.value = sel.fill;
  if (el.shapeNoFill) el.shapeNoFill.checked = Boolean(sel.noFill);
  if (el.shapeStroke && sel.stroke && sel.stroke !== 'none') el.shapeStroke.value = sel.stroke;
  if (el.shapeNoStroke) el.shapeNoStroke.checked = Boolean(sel.noStroke);
  if (el.shapeStrokeWidth && sel.strokeWidth) el.shapeStrokeWidth.value = String(sel.strokeWidth);
  if (el.shapeStrokeDash) el.shapeStrokeDash.value = sel.strokeDash || 'solid';
  if (el.shapeRadius && (sel.type === 'rect' || sel.type === 'roundRect')) {
    const r = Number.isFinite(sel.radius) ? sel.radius : sel.type === 'roundRect' ? 10 : 0;
    el.shapeRadius.value = String(r);
    if (el.shapeRadiusVal) el.shapeRadiusVal.textContent = String(r);
  }
  if (el.shapeTextColor) el.shapeTextColor.value = sel.textColor || sel.color || '#0f172a';
  if (el.shapeFontSize) el.shapeFontSize.value = String(sel.fontSize || (sel.type === 'text' ? 14 : 13));
  if (el.shapeText) el.shapeText.value = sel.type === 'text' ? sel.text || '' : sel.label || '';
}

function renderSvgStudioCanvas(draftItem = null, overlayState = {}) {
  if (!el.svgDrawCanvas) return;
  const w = Math.max(160, Math.min(1400, parseInt(el.shapeWidth?.value, 10) || 680));
  const h = Math.max(120, Math.min(900, parseInt(el.shapeHeight?.value, 10) || 300));
  el.svgDrawCanvas.setAttribute('width', String(w));
  el.svgDrawCanvas.setAttribute('height', String(h));
  el.svgDrawCanvas.setAttribute('viewBox', `0 0 ${w} ${h}`);
  el.svgDrawCanvas.classList.toggle('mode-select', state.svgStudio.tool === 'select');
  el.svgDrawCanvas.classList.toggle('mode-vertices', state.svgStudio.tool === 'vertices');

  let inner = buildShapeSvgFromModal({ forCanvas: true });
  if (draftItem) inner += renderSvgItemMarkup(draftItem, { selected: false });
  inner += renderSvgCanvasOverlays(overlayState);
  el.svgDrawCanvas.innerHTML = inner;

  updateSvgSelectionInfo();

  if (el.svgRawInput && document.activeElement !== el.svgRawInput) {
    el.svgRawInput.value = buildShapeSvgFromModal();
  }
}

function recordSvgHistory(force = false) {
  const snap = JSON.stringify({
    items: state.svgStudio.items,
    selectedIds: state.svgStudio.selectedIds,
  });
  const hist = state.svgStudio.history;
  const idx = state.svgStudio.historyIdx;
  if (!force && idx >= 0 && hist[idx] === snap) return;
  state.svgStudio.history = hist.slice(0, idx + 1);
  state.svgStudio.history.push(snap);
  if (state.svgStudio.history.length > 60) state.svgStudio.history.shift();
  state.svgStudio.historyIdx = state.svgStudio.history.length - 1;
}

function restoreSvgHistoryAt(nextIdx) {
  const hist = state.svgStudio.history;
  if (nextIdx < 0 || nextIdx >= hist.length) return;
  try {
    const snap = JSON.parse(hist[nextIdx]);
    state.svgStudio.historyIdx = nextIdx;
    state.svgStudio.items = snap.items || [];
    state.svgStudio.items.forEach(ensureSvgItemId);
    state.svgStudio.selectedIds = snap.selectedIds || [];
    syncPropsFromSvgSelection();
    renderSvgStudioCanvas();
  } catch {}
}

function reorderSvgSelection(mode) {
  const selSet = new Set(state.svgStudio.selectedIds || []);
  if (!selSet.size || state.svgStudio.items.length < 2) return;
  const items = [...state.svgStudio.items];
  let next = items;
  if (mode === 'front') {
    next = items.filter((it) => !selSet.has(it.id)).concat(items.filter((it) => selSet.has(it.id)));
  } else if (mode === 'back') {
    next = items.filter((it) => selSet.has(it.id)).concat(items.filter((it) => !selSet.has(it.id)));
  } else if (mode === 'forward') {
    for (let i = items.length - 2; i >= 0; i--) {
      if (selSet.has(items[i].id) && !selSet.has(items[i + 1].id)) {
        [items[i], items[i + 1]] = [items[i + 1], items[i]];
      }
    }
    next = items;
  } else if (mode === 'backward') {
    for (let i = 1; i < items.length; i++) {
      if (selSet.has(items[i].id) && !selSet.has(items[i - 1].id)) {
        [items[i], items[i - 1]] = [items[i - 1], items[i]];
      }
    }
    next = items;
  }
  state.svgStudio.items = next;
  recordSvgHistory();
  renderSvgStudioCanvas();
}

function alignSvgSelection(mode) {
  const selIds = state.svgStudio.selectedIds || [];
  if (!selIds.length) return;
  const selItems = state.svgStudio.items.filter((it) => selIds.includes(it.id) && it.type !== 'raw');
  if (!selItems.length) return;
  const w = Math.max(160, parseInt(el.shapeWidth?.value, 10) || 680);
  if (selItems.length === 1) {
    const b = getSvgItemBounds(selItems[0], 0);
    if (!b) return;
    const dx = mode === 'left' ? 16 - b.x1 : w / 2 - (b.x1 + b.x2) / 2;
    moveSvgStudioItem(selItems[0], dx, 0);
  } else {
    const boundsList = selItems.map((it) => ({ it, b: getSvgItemBounds(it, 0) })).filter((x) => x.b);
    if (!boundsList.length) return;
    const anchorX =
      mode === 'left'
        ? Math.min(...boundsList.map((x) => x.b.x1))
        : boundsList.reduce((acc, x) => acc + (x.b.x1 + x.b.x2) / 2, 0) / boundsList.length;
    for (const { it, b } of boundsList) {
      const dx = mode === 'left' ? anchorX - b.x1 : anchorX - (b.x1 + b.x2) / 2;
      moveSvgStudioItem(it, dx, 0);
    }
  }
  recordSvgHistory();
  renderSvgStudioCanvas();
}

function duplicateSvgSelection() {
  const selIds = state.svgStudio.selectedIds || [];
  if (!selIds.length) return;
  const selSet = new Set(selIds);
  const idMap = new Map();
  const clones = [];
  for (const it of state.svgStudio.items) {
    if (!selSet.has(it.id)) continue;
    const copy = JSON.parse(JSON.stringify(it));
    const oldId = copy.id;
    copy.id = `s${state.svgStudio.nextId++}`;
    idMap.set(oldId, copy.id);
    moveSvgStudioItem(copy, 18, 18);
    clones.push(copy);
  }
  for (const c of clones) {
    if (c.fromId && idMap.has(c.fromId)) c.fromId = idMap.get(c.fromId);
    if (c.toId && idMap.has(c.toId)) c.toId = idMap.get(c.toId);
  }
  state.svgStudio.items.push(...clones);
  state.svgStudio.selectedIds = clones.map((c) => c.id);
  recordSvgHistory();
  renderSvgStudioCanvas();
}

function loadSvgMarkupIntoStudio(svgMarkup = null, editingRange = null) {
  state.svgStudio.editingRange = editingRange;
  state.svgStudio.selectedIds = [];
  state.svgStudio.items = [];
  state.svgStudio.nextId = 1;
  state.svgStudio.history = [];
  state.svgStudio.historyIdx = -1;

  if (svgMarkup) {
    try {
      const doc = new DOMParser().parseFromString(svgMarkup, 'image/svg+xml');
      const svgEl = doc.documentElement;
      if (svgEl && svgEl.tagName.toLowerCase() === 'svg') {
        const vb = (svgEl.getAttribute('viewBox') || '').trim().split(/\s+/).map(Number);
        const w = parseInt(svgEl.getAttribute('width') || vb[2] || '680', 10) || 680;
        const h = parseInt(svgEl.getAttribute('height') || vb[3] || '300', 10) || 300;
        if (el.shapeWidth) el.shapeWidth.value = String(Math.max(160, Math.min(1400, w)));
        if (el.shapeHeight) el.shapeHeight.value = String(Math.max(120, Math.min(900, h)));

        const children = Array.from(svgEl.children);
        const pendingTexts = [];
        let skipNextArrowHead = false;
        for (let ci = 0; ci < children.length; ci++) {
          if (skipNextArrowHead) {
            skipNextArrowHead = false;
            continue;
          }
          const ch = children[ci];
          const tag = ch.tagName.toLowerCase();
          const shapeId = ch.getAttribute('data-shape-id') || '';
          const fill = ch.getAttribute('fill') || '#dbeafe';
          const noFill = /^none$/i.test(fill);
          const strokeRaw = ch.getAttribute('stroke') || '#1d4ed8';
          const noStroke = /^none$/i.test(strokeRaw);
          const stroke = noStroke ? '#1d4ed8' : strokeRaw;
          const sw = parseFloat(ch.getAttribute('stroke-width') || '2') || 2;
          const strokeDash = parseSvgStrokeDashMode(ch.getAttribute('stroke-dasharray'));

          if (tag === 'rect') {
            const rx = parseFloat(ch.getAttribute('rx') || '0');
            const x = parseFloat(ch.getAttribute('x') || '0');
            const y = parseFloat(ch.getAttribute('y') || '0');
            const rw = parseFloat(ch.getAttribute('width') || '120');
            const rh = parseFloat(ch.getAttribute('height') || '60');
            const item = {
              id: shapeId || undefined,
              type: rx > 0 ? 'roundRect' : 'rect',
              radius: Number.isFinite(rx) ? Math.max(0, Math.min(40, rx)) : 0,
              x1: x,
              y1: y,
              x2: x + rw,
              y2: y + rh,
              fill: noFill ? '#dbeafe' : fill,
              noFill,
              stroke,
              noStroke,
              strokeWidth: sw,
              strokeDash,
              textColor: '#0f172a',
              fontSize: 13,
              label: '',
            };
            ensureSvgItemId(item);
            state.svgStudio.items.push(item);
          } else if (tag === 'ellipse' || tag === 'circle') {
            const cx = parseFloat(ch.getAttribute('cx') || '100');
            const cy = parseFloat(ch.getAttribute('cy') || '60');
            const rx = parseFloat(ch.getAttribute('rx') || ch.getAttribute('r') || '50');
            const ry = parseFloat(ch.getAttribute('ry') || ch.getAttribute('r') || '40');
            const item = {
              id: shapeId || undefined,
              type: 'ellipse',
              x1: cx - rx,
              y1: cy - ry,
              x2: cx + rx,
              y2: cy + ry,
              fill: noFill ? '#dbeafe' : fill,
              noFill,
              stroke,
              noStroke,
              strokeWidth: sw,
              strokeDash,
              textColor: '#0f172a',
              fontSize: 13,
              label: '',
            };
            ensureSvgItemId(item);
            state.svgStudio.items.push(item);
          } else if (tag === 'polygon') {
            const pts = Array.from((ch.getAttribute('points') || '').matchAll(/(-?\d+(?:\.\d+)?)[,\s]+(-?\d+(?:\.\d+)?)/g)).map(
              (m) => [parseFloat(m[1]), parseFloat(m[2])]
            );
            if (pts.length >= 3) {
              const xs = pts.map((p) => p[0]);
              const ys = pts.map((p) => p[1]);
              const item = {
                id: shapeId || undefined,
                type: 'triangle',
                x1: Math.min(...xs),
                y1: Math.min(...ys),
                x2: Math.max(...xs),
                y2: Math.max(...ys),
                points: pts.length === 3 ? undefined : pts,
                fill: noFill ? '#dbeafe' : fill,
                noFill,
                stroke,
                noStroke,
                strokeWidth: sw,
                strokeDash,
                textColor: '#0f172a',
                fontSize: 13,
                label: '',
              };
              ensureSvgItemId(item);
              state.svgStudio.items.push(item);
            } else {
              const rawIt = { id: shapeId || undefined, type: 'raw', html: ch.outerHTML };
              ensureSvgItemId(rawIt);
              state.svgStudio.items.push(rawIt);
            }
          } else if (tag === 'line') {
            let x1 = parseFloat(ch.getAttribute('x1') || '10');
            let y1 = parseFloat(ch.getAttribute('y1') || '10');
            let x2 = parseFloat(ch.getAttribute('x2') || '140');
            let y2 = parseFloat(ch.getAttribute('y2') || '10');
            let isArrow = false;
            const nextEl = children[ci + 1];
            if (nextEl && nextEl.tagName.toLowerCase() === 'polygon' && nextEl.getAttribute('data-arrow-head') === '1') {
              const headPts = Array.from(
                (nextEl.getAttribute('points') || '').matchAll(/(-?\d+(?:\.\d+)?)[,\s]+(-?\d+(?:\.\d+)?)/g)
              ).map((m) => [parseFloat(m[1]), parseFloat(m[2])]);
              if (headPts.length >= 1) {
                x2 = headPts[0][0];
                y2 = headPts[0][1];
              }
              isArrow = true;
              skipNextArrowHead = true;
            }
            const [fromId, fromPort] = (ch.getAttribute('data-from') || '').split(':');
            const [toId, toPort] = (ch.getAttribute('data-to') || '').split(':');
            const item = {
              id: shapeId || undefined,
              type: isArrow ? 'arrow' : 'line',
              x1,
              y1,
              x2,
              y2,
              fromId: fromId || undefined,
              fromPort: fromPort || undefined,
              toId: toId || undefined,
              toPort: toPort || undefined,
              fill: '#dbeafe',
              noFill: true,
              stroke,
              noStroke: false,
              strokeWidth: sw,
              strokeDash,
            };
            ensureSvgItemId(item);
            state.svgStudio.items.push(item);
          } else if (tag === 'text') {
            pendingTexts.push({
              id: shapeId || undefined,
              xRaw: ch.getAttribute('x') || '50%',
              yRaw: ch.getAttribute('y') || '50%',
              text: (ch.textContent || '').trim(),
              color: ch.getAttribute('fill') || '#0f172a',
              fontSize: parseInt(ch.getAttribute('font-size') || '14', 10) || 14,
              centered: ch.getAttribute('text-anchor') === 'middle',
            });
          } else if (tag === 'path') {
            const dStr = ch.getAttribute('d') || '';
            const pts = Array.from(dStr.matchAll(/[ML]\s*(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)/gi)).map((m) => [
              parseFloat(m[1]),
              parseFloat(m[2]),
            ]);
            if (pts.length >= 2) {
              const item = {
                id: shapeId || undefined,
                type: 'pen',
                points: pts,
                stroke,
                noStroke: false,
                strokeWidth: sw,
                strokeDash,
              };
              ensureSvgItemId(item);
              state.svgStudio.items.push(item);
            } else {
              const rawIt = { id: shapeId || undefined, type: 'raw', html: ch.outerHTML };
              ensureSvgItemId(rawIt);
              state.svgStudio.items.push(rawIt);
            }
          } else {
            const rawIt = { id: shapeId || undefined, type: 'raw', html: ch.outerHTML };
            ensureSvgItemId(rawIt);
            state.svgStudio.items.push(rawIt);
          }
        }
        // Attach centered text to enclosing/nearest shape, else keep as free text
        for (const t of pendingTexts) {
          const tx = t.xRaw.endsWith('%') ? (parseFloat(t.xRaw) / 100) * w : parseFloat(t.xRaw) || 40;
          const ty = t.yRaw.endsWith('%') ? (parseFloat(t.yRaw) / 100) * h : parseFloat(t.yRaw) || 40;
          const host =
            t.xRaw === '50%' && state.svgStudio.items.length === 1 && state.svgStudio.items[0].type !== 'raw'
              ? state.svgStudio.items[0]
              : t.centered
                ? state.svgStudio.items.find((it) => {
                    if (!SVG_CONNECTABLE_TYPES.has(it.type) || it.label) return false;
                    const b = getSvgItemBounds(it, 2);
                    return b && tx >= b.x1 && tx <= b.x2 && ty >= b.y1 && ty <= b.y2;
                  })
                : null;
          if (host) {
            host.label = t.text;
            host.textColor = t.color;
            host.fontSize = t.fontSize;
          } else {
            const textIt = {
              id: t.id || undefined,
              type: 'text',
              x: tx,
              y: ty,
              text: t.text,
              textColor: t.color,
              color: t.color,
              fontSize: t.fontSize,
            };
            ensureSvgItemId(textIt);
            state.svgStudio.items.push(textIt);
          }
        }
      }
    } catch {}
  }

  if (!svgMarkup && state.svgStudio.items.length === 0) {
    const defItem = {
      id: `s${state.svgStudio.nextId++}`,
      type: 'roundRect',
      radius: Math.max(0, Math.min(40, parseInt(el.shapeRadius?.value, 10) || 10)),
      x1: 120,
      y1: 80,
      x2: 400,
      y2: 185,
      fill: el.shapeFill?.value || '#dbeafe',
      noFill: Boolean(el.shapeNoFill?.checked),
      stroke: el.shapeStroke?.value || '#1d4ed8',
      noStroke: Boolean(el.shapeNoStroke?.checked),
      strokeWidth: parseFloat(el.shapeStrokeWidth?.value) || 2,
      strokeDash: el.shapeStrokeDash?.value || 'solid',
      textColor: el.shapeTextColor?.value || '#0f172a',
      fontSize: parseInt(el.shapeFontSize?.value, 10) || 13,
      label: el.shapeText?.value.trim() || 'Módulo',
    };
    state.svgStudio.items.push(defItem);
    state.svgStudio.selectedIds = [defItem.id];
  }

  state.svgStudio.preserveLoadedOnce = Boolean(svgMarkup);
  recordSvgHistory(true);
  renderSvgStudioCanvas();
}

function moveSvgStudioItem(it, dx, dy, movingIds = null) {
  if (it.type === 'text') {
    it.x += dx;
    it.y += dy;
  } else if (it.type === 'pen' || (it.type === 'triangle' && Array.isArray(it.points))) {
    it.points = it.points.map(([x, y]) => [x + dx, y + dy]);
  } else if (it.type !== 'raw') {
    if (it.type === 'arrow' || it.type === 'line') {
      if (it.fromId && !movingIds?.has(it.fromId)) {
        delete it.fromId;
        delete it.fromPort;
      }
      if (it.toId && !movingIds?.has(it.toId)) {
        delete it.toId;
        delete it.toPort;
      }
    }
    it.x1 += dx;
    it.y1 += dy;
    it.x2 += dx;
    it.y2 += dy;
  }
}

/* ==========================================================================
   Find & Replace + Splitter + Events
   ========================================================================== */

function clearWordFindHighlights() {
  if (!el.wordPreview) return;
  el.wordPreview.querySelectorAll('mark.word-find-hit').forEach((m) => {
    const parent = m.parentNode;
    if (!parent) return;
    parent.replaceChild(document.createTextNode(m.textContent || ''), m);
    parent.normalize();
  });
}

function highlightWordFindMatches(query) {
  clearWordFindHighlights();
  const q = String(query || '');
  if (!el.wordPreview || q.length < 2) return [];
  const lowerQ = q.toLowerCase();
  const hits = [];
  const walker = document.createTreeWalker(el.wordPreview, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      if (!node.nodeValue || !node.parentElement) return NodeFilter.FILTER_REJECT;
      if (node.parentElement.closest('.style-tag-badge, .word-drag-handle, .katex, .wt-col-bar, .wt-row-handle, .word-table-bar')) {
        return NodeFilter.FILTER_REJECT;
      }
      return node.nodeValue.toLowerCase().includes(lowerQ) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
    },
  });
  const textNodes = [];
  while (walker.nextNode()) textNodes.push(walker.currentNode);
  for (const tNode of textNodes.slice(0, 200)) {
    const txt = tNode.nodeValue;
    const idx = txt.toLowerCase().indexOf(lowerQ);
    if (idx === -1) continue;
    const frag = document.createDocumentFragment();
    if (idx > 0) frag.appendChild(document.createTextNode(txt.slice(0, idx)));
    const mark = document.createElement('mark');
    mark.className = 'word-find-hit';
    mark.textContent = txt.slice(idx, idx + q.length);
    frag.appendChild(mark);
    hits.push(mark);
    const rest = txt.slice(idx + q.length);
    if (rest) frag.appendChild(document.createTextNode(rest));
    tNode.parentNode?.replaceChild(frag, tNode);
  }
  return hits;
}

function findNextInEditor() {
  const q = el.findInput.value;
  if (!q) {
    clearWordFindHighlights();
    return;
  }
  const val = el.markdownEditor.value;
  const lowerVal = val.toLowerCase();
  const lowerQ = q.toLowerCase();
  const total = lowerVal.split(lowerQ).length - 1;
  el.findCount.textContent = `${total} coincidencia${total === 1 ? '' : 's'}`;
  const wordHits = highlightWordFindMatches(q);
  if (total === 0 && !wordHits.length) return;

  const startFrom = el.markdownEditor.selectionEnd ?? 0;
  let idx = lowerVal.indexOf(lowerQ, startFrom);
  if (idx === -1) idx = lowerVal.indexOf(lowerQ, 0);
  if (idx !== -1) {
    el.markdownEditor.focus();
    el.markdownEditor.setSelectionRange(idx, idx + q.length);
  }
  if (wordHits.length) {
    const curHitIdx = (state._wordFindIdx = ((state._wordFindIdx ?? -1) + 1) % wordHits.length);
    const activeMark = wordHits[curHitIdx];
    activeMark.classList.add('active');
    activeMark.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }
}

function initSplitter() {
  el.mainSplitter.addEventListener('mousedown', (e) => {
    e.preventDefault();
    el.mainSplitter.classList.add('dragging');
    const wsRect = el.workspace.getBoundingClientRect();
    const onMove = (ev) => {
      const ratio = Math.max(0.24, Math.min(0.76, (ev.clientX - wsRect.left) / wsRect.width));
      el.panePreview.style.flex = `${ratio} 1 0%`;
      el.paneEditor.style.flex = `${1 - ratio} 1 0%`;
    };
    const onUp = () => {
      el.mainSplitter.classList.remove('dragging');
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  });
}

/* ==========================================================================
   Bidirectional Equation Editor (Word Ribbon <-> MathLive <-> LaTeX <-> MD)
   ========================================================================== */

const WORD_EQ_SYMBOLS = {
  basic: [
    ['±', '\\pm'], ['∞', '\\infty'], ['=', '='], ['≠', '\\ne'], ['≈', '\\approx'],
    ['×', '\\times'], ['÷', '\\div'], ['≤', '\\le'], ['≥', '\\ge'], ['·', '\\cdot'],
    ['∝', '\\propto'], ['∀', '\\forall'], ['∃', '\\exists'], ['∈', '\\in'], ['∉', '\\notin'],
    ['∪', '\\cup'], ['∩', '\\cap'], ['⊂', '\\subset'], ['√', '\\sqrt{#?}'], ['°', '^\\circ'],
  ],
  greek: [
    ['α', '\\alpha'], ['β', '\\beta'], ['γ', '\\gamma'], ['δ', '\\delta'], ['ε', '\\varepsilon'],
    ['ζ', '\\zeta'], ['η', '\\eta'], ['θ', '\\theta'], ['λ', '\\lambda'], ['μ', '\\mu'],
    ['π', '\\pi'], ['ρ', '\\rho'], ['σ', '\\sigma'], ['τ', '\\tau'], ['φ', '\\varphi'],
    ['ψ', '\\psi'], ['ω', '\\omega'], ['Δ', '\\Delta'], ['Σ', '\\Sigma'], ['Ω', '\\Omega'],
  ],
  calc: [
    ['∂', '\\partial'], ['∇', '\\nabla'], ['∫', '\\int'], ['∬', '\\iint'], ['∮', '\\oint'],
    ['∑', '\\sum'], ['∏', '\\prod'], ['→', '\\to'], ['↦', '\\mapsto'], ['⇒', '\\Rightarrow'],
    ['⇔', '\\Leftrightarrow'], ['⊥', '\\perp'], ['∥', '\\parallel'], ['′', '\\prime'], ['∅', '\\emptyset'],
    ['ℝ', '\\mathbb{R}'], ['ℕ', '\\mathbb{N}'], ['ℤ', '\\mathbb{Z}'], ['ℂ', '\\mathbb{C}'], ['≡', '\\equiv'],
  ],
};

const WORD_EQ_STRUCTURES = {
  frac: {
    title: 'Fracciones',
    items: [
      { label: 'Fracción apilada', tpl: '\\frac{#@}{#?}' },
      { label: 'Fracción sesgada', tpl: '{#@}/{#?}' },
      { label: 'Derivada dy/dx', tpl: '\\frac{d#?}{dx}' },
      { label: 'Derivada parcial', tpl: '\\frac{\\partial #?}{\\partial x}' },
    ],
  },
  script: {
    title: 'Índices y potencias',
    items: [
      { label: 'Superíndice', tpl: '{#@}^{#?}' },
      { label: 'Subíndice', tpl: '{#@}_{#?}' },
      { label: 'Sub y superíndice', tpl: '{#@}_{#?}^{#?}' },
      { label: 'Exponencial e^x', tpl: 'e^{#?}' },
    ],
  },
  radical: {
    title: 'Radicales',
    items: [
      { label: 'Raíz cuadrada', tpl: '\\sqrt{#@}' },
      { label: 'Raíz n-ésima', tpl: '\\sqrt[#?]{#@}' },
      { label: 'Fórmula cuadrática', tpl: '\\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}' },
      { label: 'Norma euclídea', tpl: '\\sqrt{a^2 + b^2}' },
    ],
  },
  integral: {
    title: 'Integrales',
    items: [
      { label: 'Integral indefinida', tpl: '\\int #? \\,dx' },
      { label: 'Integral definida', tpl: '\\int_{#?}^{#?} #? \\,dx' },
      { label: 'Integral doble', tpl: '\\iint_{D} #? \\,dA' },
      { label: 'Integral de contorno', tpl: '\\oint_{C} #? \\,ds' },
    ],
  },
  largeop: {
    title: 'Operadores grandes',
    items: [
      { label: 'Sumatorio con límites', tpl: '\\sum_{i=1}^{n} #?' },
      { label: 'Sumatorio simple', tpl: '\\sum #?' },
      { label: 'Productorio', tpl: '\\prod_{i=1}^{n} #?' },
      { label: 'Gran unión', tpl: '\\bigcup_{i=1}^{n} #?' },
    ],
  },
  bracket: {
    title: 'Corchetes y llaves',
    items: [
      { label: 'Paréntesis', tpl: '\\left( #@ \\right)' },
      { label: 'Corchetes', tpl: '\\left[ #@ \\right]' },
      { label: 'Llaves', tpl: '\\left\\{ #@ \\right\\}' },
      { label: 'Valor absoluto', tpl: '\\left| #@ \\right|' },
      { label: 'Función por casos', tpl: '\\begin{cases} #? & x \\ge 0 \\\\ #? & x < 0 \\end{cases}' },
    ],
  },
  func: {
    title: 'Funciones',
    items: [
      { label: 'Seno', tpl: '\\sin\\left(#?\\right)' },
      { label: 'Coseno', tpl: '\\cos\\left(#?\\right)' },
      { label: 'Tangente', tpl: '\\tan\\left(#?\\right)' },
      { label: 'Logaritmo natural', tpl: '\\ln\\left(#?\\right)' },
      { label: 'Logaritmo base 10', tpl: '\\log_{10}\\left(#?\\right)' },
      { label: 'Exponencial', tpl: '\\exp\\left(#?\\right)' },
    ],
  },
  accent: {
    title: 'Acentos y vectores',
    items: [
      { label: 'Acento circunflejo', tpl: '\\hat{#@}' },
      { label: 'Barra superior (media)', tpl: '\\bar{#@}' },
      { label: 'Vector', tpl: '\\vec{#@}' },
      { label: 'Derivada temporal', tpl: '\\dot{#@}' },
      { label: 'Segunda derivada', tpl: '\\ddot{#@}' },
      { label: 'Tilde', tpl: '\\tilde{#@}' },
    ],
  },
  limit: {
    title: 'Límites y extremos',
    items: [
      { label: 'Límite en punto', tpl: '\\lim_{x \\to 0} #?' },
      { label: 'Límite al infinito', tpl: '\\lim_{x \\to \\infty} #?' },
      { label: 'Máximo', tpl: '\\max_{#?} #?' },
      { label: 'Mínimo', tpl: '\\min_{#?} #?' },
    ],
  },
  matrix: {
    title: 'Matrices y sistemas',
    items: [
      { label: 'Matriz 2×2 (paréntesis)', tpl: '\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}' },
      { label: 'Matriz 2×2 (corchetes)', tpl: '\\begin{bmatrix} a & b \\\\ c & d \\end{bmatrix}' },
      { label: 'Matriz 3×3', tpl: '\\begin{pmatrix} 1 & 0 & 0 \\\\ 0 & 1 & 0 \\\\ 0 & 0 & 1 \\end{pmatrix}' },
      { label: 'Vector columna', tpl: '\\begin{pmatrix} x \\\\ y \\\\ z \\end{pmatrix}' },
      { label: 'Sistema alineado', tpl: '\\begin{aligned} a &= b \\\\ c &= d \\end{aligned}' },
    ],
  },
};

function renderEqSymbolsGrid(cat = 'basic') {
  if (!el.eqSymbolsGrid) return;
  const list = WORD_EQ_SYMBOLS[cat] || WORD_EQ_SYMBOLS.basic;
  el.eqSymbolsGrid.innerHTML = '';
  for (const [glyph, tex] of list) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'eq-sym-cell';
    btn.textContent = glyph;
    btn.title = `${glyph}  (${tex})`;
    btn.addEventListener('click', () => insertEquationTemplate(tex));
    el.eqSymbolsGrid.appendChild(btn);
  }
  el.eqSymCatBtns.forEach((b) => b.classList.toggle('active', b.dataset.eqSymcat === cat));
}

function closeEqStructurePopover() {
  el.eqStructPopover?.classList.add('hidden');
  el.eqStructBtns.forEach((b) => b.classList.remove('active'));
}

function openEqStructurePopover(structKey, triggerBtn) {
  if (!el.eqStructPopover || !el.eqStructPopGrid) return;
  const isAlreadyActive = triggerBtn.classList.contains('active') && !el.eqStructPopover.classList.contains('hidden');
  closeEqStructurePopover();
  if (isAlreadyActive) return;

  const group = WORD_EQ_STRUCTURES[structKey];
  if (!group) return;

  triggerBtn.classList.add('active');
  if (el.eqStructPopTitle) el.eqStructPopTitle.textContent = group.title;
  el.eqStructPopGrid.innerHTML = '';

  const katexOk = typeof window.katex !== 'undefined';
  for (const item of group.items) {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'eq-struct-card';

    const previewTex = item.tpl.replace(/#@|#\?/g, '\\square');
    const mathBox = document.createElement('div');
    mathBox.className = 'eq-struct-card-math';
    if (katexOk) {
      try {
        mathBox.innerHTML = window.katex.renderToString(previewTex, {
          displayMode: false,
          throwOnError: false,
          strict: false,
        });
      } catch {
        mathBox.textContent = item.label;
      }
    } else {
      mathBox.textContent = previewTex;
    }

    const lbl = document.createElement('span');
    lbl.className = 'eq-struct-card-title';
    lbl.textContent = item.label;

    card.appendChild(mathBox);
    card.appendChild(lbl);
    card.addEventListener('click', () => {
      closeEqStructurePopover();
      insertEquationTemplate(item.tpl);
    });
    el.eqStructPopGrid.appendChild(card);
  }

  el.eqStructPopover.classList.remove('hidden');
}

function renderEqKatexFallback(tex, display) {
  if (!el.eqKatexFallback) return;
  if (state.mathLiveStatus === 'ready' && state.mathFieldEl) {
    el.eqKatexFallback.classList.add('hidden');
    return;
  }
  el.eqKatexFallback.classList.remove('hidden');
  const trimmed = (tex || '').trim();
  if (!trimmed) {
    el.eqKatexFallback.innerHTML = '<span class="muted-text">Vista previa KaTeX de la ecuación...</span>';
    return;
  }
  if (typeof window.katex !== 'undefined') {
    try {
      el.eqKatexFallback.innerHTML = window.katex.renderToString(trimmed, {
        displayMode: Boolean(display),
        throwOnError: false,
        strict: false,
      });
      return;
    } catch {}
  }
  el.eqKatexFallback.textContent = trimmed;
}

async function ensureMathLiveLoaded() {
  if (state.mathLiveStatus === 'ready' || state.mathLiveStatus === 'loading' || state.mathLiveStatus === 'fallback') {
    return;
  }
  state.mathLiveStatus = 'loading';
  if (el.mathliveStatus) el.mathliveStatus.textContent = 'Cargando MathLive visual...';

  try {
    const mod = await Promise.race([
      import('https://esm.run/mathlive'),
      new Promise((_, reject) => setTimeout(() => reject(new Error('Timeout cargando MathLive CDN')), 7500)),
    ]);

    const MFE = mod.MathfieldElement || window.MathfieldElement;
    if (MFE) {
      try {
        MFE.fontsDirectory = 'https://cdn.jsdelivr.net/npm/mathlive/fonts/';
        MFE.soundsDirectory = null;
      } catch {}
    }

    if (!el.eqVisualHost) return;
    const mf = document.createElement('math-field');
    mf.className = 'eq-mathfield';
    mf.setAttribute('math-virtual-keyboard-policy', 'manual');
    mf.value = el.eqLatexInput?.value || '';

    mf.addEventListener('input', () => {
      if (state.isSyncingEq) return;
      applyEquationEditToMarkdown(mf.value, { from: 'visual' });
    });

    el.eqVisualHost.innerHTML = '';
    el.eqVisualHost.appendChild(mf);
    state.mathFieldEl = mf;
    state.mathLiveStatus = 'ready';
    el.eqKatexFallback?.classList.add('hidden');
    if (el.mathliveStatus) el.mathliveStatus.textContent = 'MathLive visual listo (doble sentido)';
  } catch (err) {
    console.warn('MathLive fallback a modo KaTeX + LaTeX:', err);
    state.mathLiveStatus = 'fallback';
    if (el.mathliveStatus) el.mathliveStatus.textContent = 'Modo KaTeX + LaTeX (sin MathLive CDN)';
    renderEqKatexFallback(el.eqLatexInput?.value || '', state.activeEqDisplay);
  }
}

function refreshWordEqHighlights() {
  if (!el.wordPreview) return;
  const activeStart = state.activeEqRange ? String(state.activeEqRange.start) : null;
  el.wordPreview.querySelectorAll('.word-eq-editable').forEach((node) => {
    node.classList.toggle('eq-active', activeStart !== null && node.dataset.eqStart === activeStart);
  });
}

function updateEqUiState(tex, display, span, { from = null } = {}) {
  state.activeEqRange = span ? { start: span.start, end: span.end } : null;
  state.activeEqDisplay = Boolean(display);

  if (el.eqLinkBadge) {
    if (span) {
      el.eqLinkBadge.textContent = `Vinculada (${display ? 'Bloque $$' : 'Línea $'}) · pos ${span.start}`;
      el.eqLinkBadge.classList.add('linked');
    } else {
      el.eqLinkBadge.textContent = 'Cursor libre (editar crea ecuación en cursor)';
      el.eqLinkBadge.classList.remove('linked');
    }
  }

  el.eqModeBtns.forEach((btn) => {
    const isBlock = btn.dataset.eqMode === 'block';
    btn.classList.toggle('active', isBlock === Boolean(display));
  });

  const prevSync = state.isSyncingEq;
  state.isSyncingEq = true;
  try {
    if (from !== 'latex' && el.eqLatexInput && el.eqLatexInput.value !== tex) {
      el.eqLatexInput.value = tex;
    }
    if (from !== 'visual' && state.mathFieldEl && state.mathFieldEl.value !== tex) {
      if (typeof state.mathFieldEl.setValue === 'function') {
        state.mathFieldEl.setValue(tex, { silenceNotifications: true });
      } else {
        state.mathFieldEl.value = tex;
      }
    }
  } finally {
    state.isSyncingEq = prevSync;
  }

  renderEqKatexFallback(tex, display);
  refreshWordEqHighlights();
}

function setEqEditorOpen(open, { keepRange = false } = {}) {
  if (!el.eqEditorPanel) return;
  el.eqEditorPanel.classList.toggle('hidden', !open);
  el.btnOpenEqFromRibbon?.classList.toggle('active', open);
  if (open) {
    ensureMathLiveLoaded();
    if (!keepRange) {
      syncEquationFromMarkdownCursor({ autoOpen: false, closeIfMissing: false });
    }
  } else {
    state.activeEqRange = null;
    closeEqStructurePopover();
    refreshWordEqHighlights();
  }
}

function toggleEquationEditor() {
  if (!el.eqEditorPanel) return;
  const shouldOpen = el.eqEditorPanel.classList.contains('hidden');
  setEqEditorOpen(shouldOpen);
}

function syncEquationFromMarkdownCursor({ autoOpen = false, closeIfMissing = false } = {}) {
  if (state.isSyncingEq || !el.markdownEditor) return;
  const md = el.markdownEditor.value || '';
  const cursor = el.markdownEditor.selectionStart ?? 0;
  let spans;
  if (md.length > 40000) {
    let winStart = Math.max(0, cursor - 1500);
    if (winStart > 0) {
      const nlPrev = md.lastIndexOf('\n', winStart);
      winStart = nlPrev === -1 ? 0 : nlPrev + 1;
    }
    let winEnd = Math.min(md.length, cursor + 1500);
    const nlNext = md.indexOf('\n', winEnd);
    if (nlNext !== -1) winEnd = nlNext;
    spans = findAllMathSpans(md.slice(winStart, winEnd)).map((s) => ({
      ...s,
      start: s.start + winStart,
      end: s.end + winStart,
    }));
  } else {
    spans = findAllMathSpans(md);
  }
  const hit = spans.find((s) => cursor >= s.start && cursor <= s.end) || null;

  if (hit) {
    if (autoOpen && el.eqEditorPanel?.classList.contains('hidden')) {
      setEqEditorOpen(true, { keepRange: true });
    }
    updateEqUiState(hit.tex, hit.display, hit, { from: 'markdown' });
  } else {
    if (state.activeEqRange) {
      updateEqUiState('', state.activeEqDisplay, null, { from: 'markdown' });
    }
    if (
      closeIfMissing &&
      el.eqEditorPanel &&
      !el.eqEditorPanel.classList.contains('hidden') &&
      !document.activeElement?.closest?.('#eqEditorPanel, #eqStructPopover, math-field')
    ) {
      setEqEditorOpen(false);
    }
  }
}

function openEquationAtRange({ start, end, display }) {
  const md = el.markdownEditor.value || '';
  let spans;
  if (md.length > 40000) {
    let wS = Math.max(0, start - 1500);
    if (wS > 0) {
      const prevNl = md.lastIndexOf('\n', wS);
      wS = prevNl === -1 ? 0 : prevNl + 1;
    }
    let wE = Math.min(md.length, end + 1500);
    const nxtNl = md.indexOf('\n', wE);
    if (nxtNl !== -1) wE = nxtNl;
    spans = findAllMathSpans(md.slice(wS, wE)).map((s) => ({
      ...s,
      start: s.start + wS,
      end: s.end + wS,
    }));
  } else {
    spans = findAllMathSpans(md);
  }
  const span = spans.find((s) => s.start === start) || spans.find((s) => s.display === Boolean(display) && Math.abs(s.start - start) <= 6) || {
    start,
    end,
    display: Boolean(display),
    tex: md.slice(start, end).replace(/^\$\$?|\$\$?$/g, '').trim(),
  };

  setEqEditorOpen(true, { keepRange: true });

  // Scroll/highlight exact equation in the Markdown editor without keeping focus away from visual editor
  const before = md.slice(0, span.start);
  const lineIdx = before.split('\n').length - 1;
  const totalLines = Math.max(1, md.split('\n').length);
  el.markdownEditor.focus();
  el.markdownEditor.setSelectionRange(span.start, span.end);
  if (el.markdownEditor.scrollHeight > el.markdownEditor.clientHeight) {
    const targetScroll = Math.max(0, (lineIdx / totalLines) * el.markdownEditor.scrollHeight - el.markdownEditor.clientHeight * 0.35);
    el.markdownEditor.scrollTop = targetScroll;
  }

  updateEqUiState(span.tex, span.display, span, { from: 'word' });

  setTimeout(() => {
    if (state.mathFieldEl && state.mathLiveStatus === 'ready') {
      state.mathFieldEl.focus();
    } else {
      el.eqLatexInput?.focus();
    }
  }, 20);
}

function applyEquationEditToMarkdown(newTex, { from = 'latex', forceDisplay = null } = {}) {
  if (!el.markdownEditor) return;
  const display = forceDisplay !== null ? Boolean(forceDisplay) : state.activeEqDisplay;
  const rawTex = String(newTex ?? '');
  const md = el.markdownEditor.value || '';

  const wrapped = display
    ? `$$\n${rawTex.trim()}\n$$`
    : `$${rawTex.replace(/\s*\r?\n\s*/g, ' ').trim()}$`;

  state.isSyncingEq = true;
  try {
    let repStart = 0;
    let repEnd = 0;

    if (
      state.activeEqRange &&
      state.activeEqRange.start >= 0 &&
      state.activeEqRange.end <= md.length &&
      md.slice(state.activeEqRange.start, state.activeEqRange.end).startsWith('$')
    ) {
      repStart = state.activeEqRange.start;
      repEnd = state.activeEqRange.end;
      const updatedMd = md.slice(0, repStart) + wrapped + md.slice(repEnd);
      el.markdownEditor.value = updatedMd;
    } else {
      const cur = resolveActiveMarkdownInsertOffset({ isBlock: display });
      const curEnd = document.activeElement === el.markdownEditor ? (el.markdownEditor.selectionEnd ?? cur) : cur;
      const needsLeadNl = display && cur > 0 && md[cur - 1] !== '\n' ? '\n' : '';
      const needsTrailNl = display && curEnd < md.length && md[curEnd] !== '\n' ? '\n' : '';
      const insertion = `${needsLeadNl}${wrapped}${needsTrailNl}`;
      el.markdownEditor.value = md.slice(0, cur) + insertion + md.slice(curEnd);
      repStart = cur + needsLeadNl.length;
    }

    const nextSpan = {
      start: repStart,
      end: repStart + wrapped.length,
      display,
      tex: rawTex.trim(),
    };
    state.savedMdSelection = { start: nextSpan.end, end: nextSpan.end };
    state.activeEqRange = { start: nextSpan.start, end: nextSpan.end };
    state.activeEqDisplay = display;

    updateEditorAndPreview();
    updateEqUiState(rawTex, display, nextSpan, { from });
  } finally {
    state.isSyncingEq = false;
  }
}

function insertNewEquationAtMarkdownCursor() {
  setEqEditorOpen(true, { keepRange: true });
  state.activeEqRange = null;
  const sample = state.activeEqDisplay ? '\\int_a^b f(x)\\,dx' : 'a^2 + b^2 = c^2';
  applyEquationEditToMarkdown(sample, { from: 'new' });
  if (state.mathFieldEl && state.mathLiveStatus === 'ready') {
    state.mathFieldEl.focus();
  } else {
    el.eqLatexInput?.focus();
    el.eqLatexInput?.select();
  }
}

function insertEquationTemplate(tpl) {
  if (!tpl) return;
  setEqEditorOpen(true, { keepRange: true });
  if (state.mathFieldEl && state.mathLiveStatus === 'ready') {
    state.mathFieldEl.focus();
    if (typeof state.mathFieldEl.insert === 'function') {
      state.mathFieldEl.insert(tpl, { focus: true });
    } else {
      state.mathFieldEl.value = `${state.mathFieldEl.value || ''}${tpl}`;
    }
    applyEquationEditToMarkdown(state.mathFieldEl.value, { from: 'visual' });
    return;
  }

  const cleanTpl = tpl.replace(/#@|#\?/g, '');
  if (el.eqLatexInput) {
    insertAtCursor(el.eqLatexInput, cleanTpl);
    applyEquationEditToMarkdown(el.eqLatexInput.value, { from: 'latex' });
    el.eqLatexInput.focus();
  }
}

/* ==========================================================================
   Slash Menu (/), Context Menu, Command Palette (Ctrl+Shift+P) & Wrap Helpers
   ========================================================================== */

function foldSearchText(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
}

const SLASH_COMMANDS = [
  { id: 'h1num', label: 'Título 1 numerado', desc: 'Sección # 1.', hint: '# 1.', styleKey: 'Titulo1-Num' },
  { id: 'h2num', label: 'Título 2 numerado', desc: 'Subsección ## 1.1.', hint: '## 1.1.', styleKey: 'Titulo2-Num' },
  { id: 'h3num', label: 'Título 3 numerado', desc: 'Apartado ### 1.1.1.', hint: '### 1.1.1.', styleKey: 'Titulo3-Num' },
  { id: 'h1', label: 'Título 1', desc: 'Encabezado principal', hint: '# ', prefix: '# ' },
  { id: 'h2', label: 'Título 2', desc: 'Subtítulo de sección', hint: '## ', prefix: '## ' },
  { id: 'h3', label: 'Título 3', desc: 'Subtítulo menor', hint: '### ', prefix: '### ' },
  { id: 'normal', label: 'Párrafo Normal', desc: 'Texto estándar de Word', hint: 'Normal', styleKey: 'Normal' },
  { id: 'rev', label: 'Normal Rev (Rojo)', desc: 'Párrafo marcado para revisión', hint: '{.Normal-Rev}', styleKey: 'Normal-Rev' },
  { id: 'ok', label: 'Normal OK (Verde)', desc: 'Párrafo validado', hint: '{.Normal-OK}', styleKey: 'Normal-OK' },
  { id: 'bullet', label: 'Lista con viñetas', desc: 'Párrafo lista', hint: '- ', prefix: '- ' },
  { id: 'numbered', label: 'Lista numerada', desc: 'Párrafo numerado', hint: '1. ', prefix: '1. ' },
  { id: 'quote', label: 'Cita / Bloque destacado', desc: 'Cita textual con barra lateral', hint: '> ', prefix: '> ' },
  { id: 'table', label: 'Tabla editable', desc: 'Tabla 3x3 con fórmulas LaTeX', hint: 'Tabla', action: 'table' },
  { id: 'equation', label: 'Ecuación OMML / LaTeX', desc: 'Fórmula en bloque + editor visual', hint: '$$...$$', action: 'equation' },
  { id: 'image', label: 'Imagen redimensionable', desc: 'Subir imagen desde equipo', hint: 'Imagen', action: 'image' },
  { id: 'shape', label: 'Shape SVG vectorial', desc: 'Diagrama o caja vectorial', hint: 'SVG', action: 'shape' },
  { id: 'hr', label: 'Línea horizontal', desc: 'Separador visual de sección', hint: '---', action: 'hr' },
  { id: 'toc', label: 'Tabla de contenidos ([TOC])', desc: 'Índice automático navegable', hint: '[TOC]', action: 'toc' },
  { id: 'pagebreak', label: 'Salto de página (___)', desc: 'Inicia una página nueva en Word/PDF', hint: '___', action: 'pagebreak' },
  { id: 'sectionbreak', label: 'Salto de sección Word (***)', desc: 'Nueva sección con disposición propia en Word', hint: '***', action: 'sectionbreak' },
  { id: 'footnote', label: 'Nota al pie ([^1])', desc: 'Referencia y nota al pie de página', hint: '[^n]', action: 'footnote' },
  { id: 'comment', label: 'Comentario de revisión', desc: 'Nota lateral de autor en bloque', hint: '<!-- comment -->', action: 'comment' },
  { id: 'codeblock', label: 'Bloque de código', desc: 'Código fuente formateado', hint: '```', action: 'codeblock' },
];

function getTextareaCaretCoords(ta, pos) {
  const rect = ta.getBoundingClientRect();
  const cs = getComputedStyle(ta);
  const mirror = document.createElement('div');
  mirror.style.position = 'fixed';
  mirror.style.visibility = 'hidden';
  mirror.style.whiteSpace = 'pre-wrap';
  mirror.style.wordWrap = 'break-word';
  mirror.style.overflow = 'hidden';
  mirror.style.width = `${ta.clientWidth}px`;
  mirror.style.font = cs.font;
  mirror.style.lineHeight = cs.lineHeight;
  mirror.style.padding = cs.padding;
  mirror.style.border = cs.border;
  mirror.style.boxSizing = cs.boxSizing;
  mirror.textContent = ta.value.slice(0, pos);
  const marker = document.createElement('span');
  marker.textContent = '|';
  mirror.appendChild(marker);
  document.body.appendChild(mirror);
  const x = rect.left + marker.offsetLeft - ta.scrollLeft;
  const y = rect.top + marker.offsetTop - ta.scrollTop + parseFloat(cs.lineHeight || '20');
  mirror.remove();
  return { left: x, top: y };
}

function closeSlashMenu() {
  state.slashState = null;
  if (el.slashMenu) {
    el.slashMenu.classList.add('hidden');
    el.slashMenu.innerHTML = '';
  }
}

function positionFloatingMenu(menuEl, left, top) {
  if (!menuEl) return;
  menuEl.classList.remove('hidden');
  menuEl.style.left = '0px';
  menuEl.style.top = '0px';
  const r = menuEl.getBoundingClientRect();
  const clampedLeft = Math.max(8, Math.min(left, window.innerWidth - r.width - 10));
  const clampedTop = Math.max(8, Math.min(top, window.innerHeight - r.height - 10));
  menuEl.style.left = `${clampedLeft}px`;
  menuEl.style.top = `${clampedTop}px`;
}

function renderSlashMenuList() {
  if (!el.slashMenu || !state.slashState) return;
  const { items, activeIdx, coords } = state.slashState;
  if (!items.length) {
    closeSlashMenu();
    return;
  }
  el.slashMenu.innerHTML = items
    .map(
      (item, idx) => `
      <button type="button" class="slash-item${idx === activeIdx ? ' active' : ''}" data-slash-id="${item.id}">
        <span><strong>${escapeHtml(item.label)}</strong></span>
        <span style="font-size:10.5px;opacity:0.75;">${escapeHtml(item.hint)}</span>
      </button>`
    )
    .join('');
  positionFloatingMenu(el.slashMenu, coords.left, coords.top);
}

function detectSlashTriggerAndRender(targetType, wordEditable = null) {
  if (!el.slashMenu) return;

  if (targetType === 'markdown') {
    const ta = el.markdownEditor;
    const caret = ta.selectionStart ?? 0;
    if ((ta.selectionEnd ?? 0) !== caret) {
      closeSlashMenu();
      return;
    }
    const textUpToCaret = ta.value.slice(0, caret);
    const lineStart = textUpToCaret.lastIndexOf('\n') + 1;
    const linePrefix = textUpToCaret.slice(lineStart);
    const m = linePrefix.match(/(?:^|\s)(\/([^\s/]*))$/);
    if (!m) {
      closeSlashMenu();
      return;
    }
    const q = foldSearchText(m[2] || '');
    const items = SLASH_COMMANDS.filter(
      (c) => foldSearchText(c.label).includes(q) || foldSearchText(c.desc).includes(q) || foldSearchText(c.hint).includes(q)
    );
    const slashStart = caret - m[1].length;
    state.slashState = {
      targetType: 'markdown',
      startPos: slashStart,
      endPos: caret,
      activeIdx: 0,
      items,
      coords: getTextareaCaretCoords(ta, slashStart),
    };
    renderSlashMenuList();
    return;
  }

  if (targetType === 'word' && wordEditable) {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !sel.isCollapsed) {
      closeSlashMenu();
      return;
    }
    const range = sel.getRangeAt(0);
    if (!wordEditable.contains(range.endContainer) || range.endContainer.nodeType !== Node.TEXT_NODE) {
      closeSlashMenu();
      return;
    }
    const nodeText = range.endContainer.textContent || '';
    const before = nodeText.slice(0, range.endOffset);
    const m = before.match(/(?:^|\s)(\/([^\s/]*))$/);
    if (!m) {
      closeSlashMenu();
      return;
    }
    const q = foldSearchText(m[2] || '');
    const items = SLASH_COMMANDS.filter(
      (c) => foldSearchText(c.label).includes(q) || foldSearchText(c.desc).includes(q) || foldSearchText(c.hint).includes(q)
    );
    const r = range.getBoundingClientRect();
    const fallbackRect = wordEditable.getBoundingClientRect();
    state.slashState = {
      targetType: 'word',
      wordEditable,
      textNode: range.endContainer,
      slashOffset: range.endOffset - m[1].length,
      endOffset: range.endOffset,
      activeIdx: 0,
      items,
      coords: {
        left: r.left > 0 ? r.left : fallbackRect.left + 20,
        top: r.bottom > 0 ? r.bottom + 4 : fallbackRect.bottom + 4,
      },
    };
    renderSlashMenuList();
  }
}

function applySlashCommand(cmdId) {
  const cmd = SLASH_COMMANDS.find((c) => c.id === cmdId);
  const slash = state.slashState;
  closeSlashMenu();
  if (!cmd || !slash) return;

  if (slash.targetType === 'markdown') {
    const ta = el.markdownEditor;
    const before = ta.value.slice(0, slash.startPos);
    const after = ta.value.slice(slash.endPos);
    ta.value = before + after;
    ta.selectionStart = ta.selectionEnd = slash.startPos;

    if (cmd.action === 'table') {
      insertAtCursor(ta, `\n| Columna 1 | Columna 2 | Columna 3 |\n| --- | --- | --- |\n| Dato A | Dato B | Dato C |\n`);
    } else if (cmd.action === 'equation') {
      insertNewEquationAtMarkdownCursor();
      return;
    } else if (cmd.action === 'image') {
      updateEditorAndPreview({ immediateHistory: true });
      el.imageInsertInput?.click();
      return;
    } else if (cmd.action === 'shape') {
      updateEditorAndPreview({ immediateHistory: true });
      el.btnOpenShapeModal?.click();
      return;
    } else if (cmd.action === 'hr') {
      insertAtCursor(ta, `\n---\n\n`);
    } else if (cmd.action === 'toc' || cmd.action === 'pagebreak' || cmd.action === 'sectionbreak' || cmd.action === 'footnote' || cmd.action === 'comment' || cmd.action === 'codeblock') {
      insertSpecialBlockTool(cmd.action);
      return;
    } else if (cmd.prefix) {
      const lineStart = ta.value.lastIndexOf('\n', slash.startPos - 1) + 1;
      const lineEndIdx = ta.value.indexOf('\n', slash.startPos);
      const lineEnd = lineEndIdx === -1 ? ta.value.length : lineEndIdx;
      const curLine = ta.value.slice(lineStart, lineEnd);
      const nextLine = curLine.replace(/^(?:#{1,3}\s+|>\s+|\s*(?:[-*]|\d+\.)\s+)/, '');
      const updated = cmd.prefix + nextLine;
      ta.value = ta.value.slice(0, lineStart) + updated + ta.value.slice(lineEnd);
      ta.focus();
      ta.setSelectionRange(lineStart + cmd.prefix.length, lineStart + cmd.prefix.length);
    } else if (cmd.styleKey) {
      const lineStart = ta.value.lastIndexOf('\n', slash.startPos - 1) + 1;
      const lineEndIdx = ta.value.indexOf('\n', slash.startPos);
      const lineEnd = lineEndIdx === -1 ? ta.value.length : lineEndIdx;
      const transformed = transformLineToStyle(ta.value.slice(lineStart, lineEnd), cmd.styleKey);
      const updated = ta.value.slice(0, lineStart) + transformed + ta.value.slice(lineEnd);
      const stDef = state.stylesRegistry.find((s) => s.key === cmd.styleKey);
      ta.value = /^Titulo[1-4]-Num$/.test(cmd.styleKey) || stDef?.numberedHeading
        ? renumberMarkdownNumberedHeadings(updated)
        : updated;
      ta.focus();
    }
    updateEditorAndPreview({ immediateHistory: true });
    return;
  }

  if (slash.targetType === 'word' && slash.wordEditable) {
    const tn = slash.textNode;
    if (tn && tn.parentNode) {
      const val = tn.textContent || '';
      tn.textContent = val.slice(0, slash.slashOffset) + val.slice(slash.endOffset);
    }
    syncWordEditableToMarkdown(slash.wordEditable);
    const lineStart = Number(slash.wordEditable.dataset.lineStart);
    const lineEnd = Number(slash.wordEditable.dataset.lineEnd ?? lineStart);
    const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
    const cleanBody = (lines[lineStart] || '').trim();

    if (cmd.action === 'table') {
      const tpl = ['| Columna 1 | Columna 2 | Columna 3 |', '| --- | --- | --- |', '| Dato A | Dato B | Dato C |'];
      lines.splice(lineStart, Math.max(1, lineEnd - lineStart + 1), ...tpl);
      el.markdownEditor.value = lines.join('\n');
      updateEditorAndPreview({ immediateHistory: true });
      const cell = el.wordPreview?.querySelector(`.word-table-wrap[data-line-start="${lineStart}"] td[data-r="1"][data-c="0"], .word-table-wrap[data-line-start="${lineStart}"] th[data-r="0"][data-c="0"]`);
      cell?.focus();
      return;
    }
    if (cmd.action === 'equation') {
      lines.splice(lineStart, Math.max(1, lineEnd - lineStart + 1), '$$', 'x^2 + y^2 = z^2', '$$');
      el.markdownEditor.value = lines.join('\n');
      updateEditorAndPreview({ immediateHistory: true });
      setEqEditorOpen(true);
      const spans = findAllMathSpans(el.markdownEditor.value);
      const added = spans.find((s) => el.markdownEditor.value.slice(0, s.start).split('\n').length - 1 >= lineStart);
      if (added) openEquationAtRange(added);
      return;
    }
    if (cmd.action === 'image') {
      el.imageInsertInput?.click();
      return;
    }
    if (cmd.action === 'shape') {
      el.btnOpenShapeModal?.click();
      return;
    }
    if (cmd.action === 'hr') {
      lines.splice(lineStart, Math.max(1, lineEnd - lineStart + 1), '---', '', '');
      el.markdownEditor.value = lines.join('\n');
      updateEditorAndPreview({ immediateHistory: true });
      return;
    }
    if (cmd.prefix) {
      const stripped = cleanBody.replace(/^(?:#{1,3}\s+|>\s+|\s*(?:[-*]|\d+\.)\s+)/, '');
      lines[lineStart] = `${cmd.prefix}${stripped}`;
      el.markdownEditor.value = lines.join('\n');
      updateEditorAndPreview({ immediateHistory: true });
      const node = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${lineStart}"]`);
      node?.focus();
      return;
    }
    if (cmd.styleKey) {
      lines[lineStart] = transformLineToStyle(cleanBody, cmd.styleKey);
      const stDef = state.stylesRegistry.find((s) => s.key === cmd.styleKey);
      el.markdownEditor.value = /^Titulo[1-4]-Num$/.test(cmd.styleKey) || stDef?.numberedHeading
        ? renumberMarkdownNumberedHeadings(lines.join('\n'))
        : lines.join('\n');
      updateEditorAndPreview({ immediateHistory: true });
      const node = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${lineStart}"]`);
      node?.focus();
    }
  }
}

function hideContextMenu() {
  if (!el.ctxMenu) return;
  el.ctxMenu.classList.add('hidden');
  el.ctxMenu.innerHTML = '';
}

function showContextMenu(clientX, clientY, items) {
  if (!el.ctxMenu || !items.length) return;
  el.ctxMenu.innerHTML = '';
  for (const item of items) {
    if (item.type === 'sep') {
      const sep = document.createElement('div');
      sep.className = 'ctx-sep';
      el.ctxMenu.appendChild(sep);
      continue;
    }
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'ctx-item';
    if (item.danger) btn.style.color = '#b91c1c';
    const lbl = document.createElement('span');
    lbl.textContent = item.label;
    btn.appendChild(lbl);
    if (item.shortcut) {
      const sc = document.createElement('span');
      sc.style.fontSize = '10.5px';
      sc.style.opacity = '0.7';
      sc.textContent = item.shortcut;
      btn.appendChild(sc);
    }
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      hideContextMenu();
      item.onClick?.();
    });
    el.ctxMenu.appendChild(btn);
  }
  positionFloatingMenu(el.ctxMenu, clientX, clientY);
}

function applyWrapToken(tok) {
  const wrapSimpleTag = (cur, tag) => {
    const o = `<${tag}>`;
    const c = `</${tag}>`;
    return cur.startsWith(o) && cur.endsWith(c) ? cur.slice(o.length, -c.length) : `${o}${cur}${c}`;
  };

  const selCells = getSelectedTableCells();
  if (selCells.length > 0) {
    const tableWrap = selCells[0].closest('.word-table-wrap');
    for (const cell of selCells) {
      const cur = domNodeToInlineMarkdown(cell).trim();
      if (!cur) continue;
      let nextMd;
      if (tok === 'u' || tok === 'sub' || tok === 'sup') {
        nextMd = wrapSimpleTag(cur, tok);
      } else {
        nextMd =
          cur.startsWith(tok) && cur.endsWith(tok) && cur.length > tok.length * 2
            ? cur.slice(tok.length, -tok.length)
            : `${tok}${cur}${tok}`;
      }
      cell.innerHTML = renderInlineMarkdownWithKatex(nextMd);
    }
    if (tableWrap) syncWordTableToMarkdown(tableWrap);
    recordHistorySnapshot({ immediate: true });
    return;
  }

  const selWordBlocks = getSelectedWordTextBlocks();
  const activeWordEl =
    document.activeElement?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td') ||
    selWordBlocks[0];
  if (activeWordEl) {
    if (tok === '**') {
      document.execCommand('bold');
    } else if (tok === '*') {
      document.execCommand('italic');
    } else if (tok === 'u') {
      document.execCommand('underline');
    } else if (tok === '~~') {
      document.execCommand('strikeThrough');
    } else if (tok === 'sub') {
      document.execCommand('subscript');
    } else if (tok === 'sup') {
      document.execCommand('superscript');
    } else if (tok === '`') {
      const selText = window.getSelection()?.toString() || 'código';
      document.execCommand('insertHTML', false, `<code>${escapeHtml(selText)}</code>`);
    }
    const tableCell = activeWordEl.closest('.word-table th, .word-table td');
    if (tableCell) {
      const tableWrap = tableCell.closest('.word-table-wrap');
      if (tableWrap) syncWordTableToMarkdown(tableWrap);
    } else if (selWordBlocks.length > 1) {
      syncAllWordBlocksToMarkdown();
    } else {
      syncWordEditableToMarkdown(activeWordEl);
    }
    recordHistorySnapshot({ immediate: true });
    return;
  }

  const ta = el.markdownEditor;
  const start = ta.selectionStart ?? 0;
  const end = ta.selectionEnd ?? 0;
  const sel = ta.value.slice(start, end) || 'texto';
  const open = tok === 'u' || tok === 'sub' || tok === 'sup' ? `<${tok}>` : tok;
  const close = tok === 'u' || tok === 'sub' || tok === 'sup' ? `</${tok}>` : tok;
  const wrapped = `${open}${sel}${close}`;
  ta.value = ta.value.slice(0, start) + wrapped + ta.value.slice(end);
  ta.focus();
  ta.setSelectionRange(start + open.length, start + open.length + sel.length);
  updateEditorAndPreview({ immediateHistory: true });
}

/* ==========================================================================
   Portapapeles, Limpiar Formato, Herramientas de Párrafo y Conversiones
   ========================================================================== */

function clearFormattingSelection({ silent = false, targetOrigin = null } = {}) {
  const stripInlineSyntax = (s) =>
    String(s || '')
      .replace(/<\/?(?:span|font|u|sub|sup|b|strong|i|em|s|del|strike|code)(?:\s+[^>]*)?>/gi, '')
      .replace(/\*\*\*([\s\S]*?)\*\*\*/g, '$1')
      .replace(/\*\*([\s\S]*?)\*\*/g, '$1')
      .replace(/\*([^*\n]+?)\*/g, '$1')
      .replace(/~~([\s\S]*?)~~/g, '$1')
      .replace(/`([^`\n]+?)`/g, '$1');

  const selCells = getSelectedTableCells();
  if (selCells.length > 0 && targetOrigin !== 'markdown') {
    const tw = selCells[0].closest('.word-table-wrap');
    for (const c of selCells) {
      c.textContent = stripInlineSyntax(domNodeToInlineMarkdown(c));
    }
    if (tw) syncWordTableToMarkdown(tw);
    recordHistorySnapshot({ immediate: true });
    return;
  }

  const ta = el.markdownEditor;
  const mdStart = ta === document.activeElement ? ta.selectionStart ?? 0 : state.savedMdSelection?.start ?? 0;
  const mdEnd = ta === document.activeElement ? ta.selectionEnd ?? 0 : state.savedMdSelection?.end ?? 0;
  if ((targetOrigin === 'markdown' || state.lastEditorSide === 'markdown') && mdEnd > mdStart) {
    const clean = stripInlineSyntax(ta.value.slice(mdStart, mdEnd));
    ta.value = ta.value.slice(0, mdStart) + clean + ta.value.slice(mdEnd);
    ta.focus();
    ta.setSelectionRange(mdStart, mdStart + clean.length);
    updateEditorAndPreview({ immediateHistory: true });
    return;
  }
  if (targetOrigin === 'markdown' && ta) {
    const val = ta.value || '';
    const ls = val.lastIndexOf('\n', Math.max(0, mdStart - 1)) + 1;
    let le = val.indexOf('\n', mdStart);
    if (le === -1) le = val.length;
    const rawLine = val.slice(ls, le);
    const parsed = parseStyleAttr(rawLine);
    const cleanLine = stripInlineSyntax(parsed.text).replace(/^#{1,6}\s+/, '').trim();
    if (cleanLine && cleanLine !== rawLine) {
      ta.value = val.slice(0, ls) + cleanLine + val.slice(le);
      ta.setSelectionRange(ls, ls + cleanLine.length);
      updateEditorAndPreview({ immediateHistory: true });
      return;
    }
  }

  const sel = window.getSelection();
  const selWordBlocks = getSelectedWordTextBlocks();
  const selAnchorEl = sel?.anchorNode
    ? sel.anchorNode.nodeType === Node.TEXT_NODE
      ? sel.anchorNode.parentElement
      : sel.anchorNode
    : null;
  const activeWordEl =
    document.activeElement?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td') ||
    selAnchorEl?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td') ||
    selWordBlocks[0];
  if (activeWordEl) {
    if (sel && !sel.isCollapsed && sel.rangeCount > 0 && activeWordEl.contains(sel.getRangeAt(0).commonAncestorContainer)) {
      const r = sel.getRangeAt(0);
      const txt = r.toString();
      r.deleteContents();
      r.insertNode(document.createTextNode(txt));
    } else if (selWordBlocks.length > 0) {
      for (const b of selWordBlocks) b.textContent = stripInlineSyntax(domNodeToInlineMarkdown(b));
    } else {
      activeWordEl.textContent = stripInlineSyntax(domNodeToInlineMarkdown(activeWordEl));
    }
    const cell = activeWordEl.closest('.word-table th, .word-table td');
    if (cell) {
      const tw = cell.closest('.word-table-wrap');
      if (tw) syncWordTableToMarkdown(tw);
    } else if (selWordBlocks.length > 1) {
      syncAllWordBlocksToMarkdown();
    } else {
      syncWordEditableToMarkdown(activeWordEl);
    }
    recordHistorySnapshot({ immediate: true });
    return;
  }
  if (!silent) showToast('Selecciona texto para limpiar su formato', 'info', 2000);
}

function clearFormatPainterMode() {
  state.copiedFormat = null;
  state.formatPainterSticky = false;
  el.btnFormatPainter?.classList.remove('active', 'sticky');
  document.body.classList.remove('format-painter-active');
}

function clearFormattingStickyMode() {
  state.clearFormattingSticky = false;
  el.btnClearFormatting?.classList.remove('active', 'sticky');
  document.body.classList.remove('clear-format-active');
}

function deactivateStickyFormatModes({ except = null } = {}) {
  if (except !== 'painter' && (state.copiedFormat || state.formatPainterSticky)) {
    clearFormatPainterMode();
  }
  if (except !== 'clear' && state.clearFormattingSticky) {
    clearFormattingStickyMode();
  }
}

function parseInlineStyleString(styleStr) {
  const out = {};
  for (const decl of String(styleStr || '').split(';')) {
    const idx = decl.indexOf(':');
    if (idx === -1) continue;
    const k = decl.slice(0, idx).trim().toLowerCase();
    const v = decl.slice(idx + 1).trim();
    if (k && v) out[k] = v;
  }
  return out;
}

function stripInlineFormatWrappers(s) {
  return String(s || '')
    .replace(/<\/?(?:span|font|u|sub|sup|b|strong|i|em|s|del|strike|code)(?:\s+[^>]*)?>/gi, '')
    .replace(/\*\*\*([\s\S]*?)\*\*\*/g, '$1')
    .replace(/\*\*([\s\S]*?)\*\*/g, '$1')
    .replace(/\*([^*\n]+?)\*/g, '$1')
    .replace(/~~([\s\S]*?)~~/g, '$1');
}

function wrapInlineFormatTokens(rawMd, fmt) {
  let core = stripInlineFormatWrappers(rawMd);
  if (!core.trim()) return core;
  if (fmt.bold) core = `**${core}**`;
  if (fmt.italic) core = `*${core}*`;
  if (fmt.underline) core = `<u>${core}</u>`;
  if (fmt.strike) core = `~~${core}~~`;
  const styleParts = [];
  if (fmt.color) styleParts.push(`color:${fmt.color}`);
  if (fmt.fontFamily) styleParts.push(`font-family:${fmt.fontFamily}`);
  if (fmt.fontSizePt) styleParts.push(`font-size:${fmt.fontSizePt}pt`);
  if (styleParts.length) core = `<span style="${styleParts.join(';')}">${core}</span>`;
  return core;
}

function captureFormatFromSelection({ forceCapture = false, sticky = false } = {}) {
  deactivateStickyFormatModes({ except: 'painter' });
  if (state.copiedFormat && !forceCapture) {
    clearFormatPainterMode();
    return;
  }
  if (state.copiedFormat && forceCapture) {
    state.formatPainterSticky = sticky;
    el.btnFormatPainter?.classList.toggle('sticky', sticky);
    return;
  }

  let fmt = {
    styleKey: 'Normal',
    align: 'left',
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    color: null,
    fontFamily: null,
    fontSizePt: null,
  };

  const ta = el.markdownEditor;
  const wordSel = window.getSelection();
  const activeWordEl =
    document.activeElement?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td');
  const wordAnchorNode =
    wordSel && wordSel.rangeCount > 0 && el.wordPreview?.contains(wordSel.anchorNode)
      ? wordSel.anchorNode
      : state.savedWordRange && el.wordPreview?.contains(state.savedWordRange.startContainer)
        ? state.savedWordRange.startContainer
        : activeWordEl || null;

  const preferMarkdown =
    document.activeElement === ta ||
    state.lastEditorSide === 'markdown' ||
    (!wordAnchorNode && ta && (ta.selectionEnd ?? 0) > (ta.selectionStart ?? 0));

  if (!preferMarkdown && wordAnchorNode) {
    const anchorEl =
      wordAnchorNode.nodeType === Node.TEXT_NODE ? wordAnchorNode.parentElement : wordAnchorNode;
    const blockEl = anchorEl?.closest?.('.word-block');
    const spanEl = anchorEl?.closest?.('span[style]');
    const inlineStyle = parseInlineStyleString(spanEl?.getAttribute('style') || '');
    const clsStyle = blockEl ? Array.from(blockEl.classList).find((c) => c.startsWith('ws-')) : null;
    if (clsStyle) fmt.styleKey = clsStyle.slice(3);
    if (blockEl?.classList.contains('align-center')) fmt.align = 'center';
    else if (blockEl?.classList.contains('align-right')) fmt.align = 'right';
    else if (blockEl?.classList.contains('align-justify')) fmt.align = 'justify';

    fmt.bold =
      Boolean(anchorEl?.closest?.('strong, b')) ||
      /^(?:bold|[6-9]\d\d)$/i.test(inlineStyle['font-weight'] || '');
    fmt.italic =
      Boolean(anchorEl?.closest?.('em, i')) ||
      /italic|oblique/i.test(inlineStyle['font-style'] || '');
    fmt.underline =
      Boolean(anchorEl?.closest?.('u')) ||
      /underline/i.test(inlineStyle['text-decoration'] || '');
    fmt.strike =
      Boolean(anchorEl?.closest?.('s, del, strike')) ||
      /line-through/i.test(inlineStyle['text-decoration'] || '');
    fmt.color = cssColorToHex(inlineStyle.color || spanEl?.style?.color || '') || null;
    if (inlineStyle['font-family']) {
      fmt.fontFamily = inlineStyle['font-family'].split(',')[0].replace(/^['"]|['"]$/g, '').trim() || null;
    }
    if (inlineStyle['font-size']) {
      const mPt = inlineStyle['font-size'].match(/^(\d+(?:\.\d+)?)pt$/i);
      if (mPt) fmt.fontSizePt = parseFloat(mPt[1]);
    }
  } else if (ta) {
    const pos = ta.selectionStart ?? state.savedMdSelection?.start ?? 0;
    const endPos = ta.selectionEnd ?? state.savedMdSelection?.end ?? pos;
    const text = ta.value || '';
    const ls = text.lastIndexOf('\n', Math.max(0, pos - 1)) + 1;
    let le = text.indexOf('\n', pos);
    if (le === -1) le = text.length;
    const line = text.slice(ls, le);
    const parsed = parseStyleAttr(line);
    fmt.styleKey = parsed.styleKey || 'Normal';
    fmt.align = parsed.align || 'left';
    const sample = endPos > pos ? text.slice(pos, endPos) : parsed.text;
    const relS = Math.max(0, Math.min(pos - ls, parsed.text.length));
    const relE = Math.max(relS, Math.min(endPos - ls, parsed.text.length));
    const pBefore = parsed.text.slice(0, relS);
    const pAfter = parsed.text.slice(relE);
    fmt.bold =
      /\*\*[\s\S]+?\*\*|<strong\b|<b\b/i.test(sample) ||
      ((pBefore.match(/\*\*/g)?.length || 0) % 2 === 1 && /\*\*/.test(pAfter));
    fmt.italic =
      /(?:^|[^*])\*[^*\n]+?\*(?:[^*]|$)|<em\b|<i\b/i.test(sample) ||
      ((pBefore.replace(/\*\*/g, '').match(/\*/g)?.length || 0) % 2 === 1 && /\*/.test(pAfter.replace(/\*\*/g, '')));
    fmt.underline =
      /<u>[\s\S]+?<\/u>/i.test(sample) ||
      (/<u>(?![\s\S]*<\/u>)/i.test(pBefore) && /<\/u>/i.test(pAfter));
    fmt.strike =
      /~~[\s\S]+?~~|<s\b|<del\b/i.test(sample) ||
      ((pBefore.match(/~~/g)?.length || 0) % 2 === 1 && /~~/.test(pAfter));
    const spanM = sample.match(/<span\s+style=["']([^"']+)["']\s*>/i) || parsed.text.match(/<span\s+style=["']([^"']+)["']\s*>/i);
    if (spanM) {
      const stMap = parseInlineStyleString(spanM[1]);
      fmt.color = cssColorToHex(stMap.color || '') || null;
      if (stMap['font-family']) {
        fmt.fontFamily = stMap['font-family'].split(',')[0].replace(/^['"]|['"]$/g, '').trim() || null;
      }
      const mPt = (stMap['font-size'] || '').match(/^(\d+(?:\.\d+)?)pt$/i);
      if (mPt) fmt.fontSizePt = parseFloat(mPt[1]);
    }
  }

  state.copiedFormat = fmt;
  state.formatPainterSticky = sticky;
  el.btnFormatPainter?.classList.add('active');
  el.btnFormatPainter?.classList.toggle('sticky', sticky);
  document.body.classList.add('format-painter-active');
  showToast(
    sticky
      ? `Copiar formato continuo (${fmt.styleKey}). Pulsa Esc u otro botón para salir.`
      : `Formato copiado (${fmt.styleKey}). Haz clic o selecciona el texto destino.`,
    'info',
    2600
  );
}

function applyCopiedFormatToSelection(targetOrigin = null) {
  const fmt = state.copiedFormat;
  if (!fmt) return;
  if (!state.formatPainterSticky) clearFormatPainterMode();

  const selCells = getSelectedTableCells();
  if (selCells.length > 0 && targetOrigin !== 'markdown') {
    const tw = selCells[0].closest('.word-table-wrap');
    for (const cell of selCells) {
      const nextMd = wrapInlineFormatTokens(domNodeToInlineMarkdown(cell).trim(), fmt);
      cell.innerHTML = nextMd ? renderInlineMarkdownWithKatex(nextMd) : '';
    }
    if (tw) syncWordTableToMarkdown(tw);
    recordHistorySnapshot({ immediate: true });
    showToast('Formato aplicado a las celdas', 'success', 1800);
    return;
  }

  const ta = el.markdownEditor;
  if (targetOrigin === 'markdown' || document.activeElement === ta) {
    const s = ta.selectionStart ?? state.savedMdSelection?.start ?? 0;
    const e = ta.selectionEnd ?? state.savedMdSelection?.end ?? s;
    const val = ta.value || '';
    const ls = val.lastIndexOf('\n', Math.max(0, s - 1)) + 1;
    let le = val.indexOf('\n', e);
    if (le === -1) le = val.length;
    const isSubLine = e > s && !val.slice(s, e).includes('\n') && (e - s) < (le - ls);

    if (isSubLine) {
      const nextSlice = wrapInlineFormatTokens(val.slice(s, e), fmt);
      ta.value = val.slice(0, s) + nextSlice + val.slice(e);
      ta.setSelectionRange(s, s + nextSlice.length);
      state.savedMdSelection = { start: s, end: s + nextSlice.length };
      updateEditorAndPreview({ immediateHistory: true });
      showToast('Formato aplicado a la selección', 'success', 1800);
      return;
    }

    const lines = val.replace(/\r\n/g, '\n').split('\n');
    const beforeS = val.slice(0, s).split('\n').length - 1;
    const beforeE = val.slice(0, e).split('\n').length - 1;
    for (let i = beforeS; i <= beforeE && i < lines.length; i++) {
      if (!lines[i].trim() && beforeS !== beforeE) continue;
      let nextLine = transformLineToStyle(lines[i], fmt.styleKey || 'Normal');
      const parsed = parseStyleAttr(nextLine);
      const styledText = wrapInlineFormatTokens(parsed.text, fmt);
      const tokens = [];
      if (parsed.styleKey && parsed.styleKey !== 'Normal' && !/^Titulo[1-4](?:-Num)?$/.test(parsed.styleKey)) {
        tokens.push(`.${parsed.styleKey}`);
      } else if (/\{\.([A-Za-z0-9_-]+)/.test(nextLine) && parsed.styleKey) {
        tokens.push(`.${parsed.styleKey}`);
      }
      if (fmt.align && fmt.align !== 'left') tokens.push(`.align-${fmt.align}`);
      lines[i] = tokens.length ? `${styledText} {${tokens.join(' ')}}` : styledText;
    }
    ta.value = lines.join('\n');
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Formato aplicado', 'success', 1800);
    return;
  }

  const sel = window.getSelection();
  const selWordBlocks = getSelectedWordTextBlocks();
  const selAnchorEl = sel?.anchorNode
    ? sel.anchorNode.nodeType === Node.TEXT_NODE
      ? sel.anchorNode.parentElement
      : sel.anchorNode
    : null;
  const activeWordEl =
    document.activeElement?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td') ||
    selAnchorEl?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td') ||
    selWordBlocks[0];
  if (!activeWordEl) return;

  const hasRangeInBlock = Boolean(
    sel && !sel.isCollapsed && sel.rangeCount > 0 && activeWordEl.contains(sel.getRangeAt(0).commonAncestorContainer)
  );
  const selectedLen = hasRangeInBlock ? sel.getRangeAt(0).toString().trim().length : 0;
  const fullLen = (activeWordEl.textContent || '').trim().length;
  const isPartialInline = hasRangeInBlock && selectedLen > 0 && selectedLen < fullLen && selWordBlocks.length <= 1;

  if (isPartialInline) {
    const r = sel.getRangeAt(0);
    const wrappedMd = wrapInlineFormatTokens(r.toString(), fmt);
    const holder = document.createElement('span');
    holder.innerHTML = renderInlineMarkdownWithKatex(wrappedMd);
    r.deleteContents();
    const frag = document.createDocumentFragment();
    while (holder.firstChild) frag.appendChild(holder.firstChild);
    r.insertNode(frag);
    const cell = activeWordEl.closest('.word-table th, .word-table td');
    if (cell) {
      const tw = cell.closest('.word-table-wrap');
      if (tw) syncWordTableToMarkdown(tw);
    } else {
      syncWordEditableToMarkdown(activeWordEl);
    }
    recordHistorySnapshot({ immediate: true });
    showToast('Formato de carácter aplicado', 'success', 1800);
    return;
  }

  const targetBlocks = selWordBlocks.length ? selWordBlocks : [activeWordEl];
  const hasInlineFmt = Boolean(fmt.bold || fmt.italic || fmt.underline || fmt.strike || fmt.color || fmt.fontFamily || fmt.fontSizePt);
  for (const b of targetBlocks) {
    const cleanMd = stripInlineFormatWrappers(domNodeToInlineMarkdown(b).trim());
    const nextMd = hasInlineFmt ? wrapInlineFormatTokens(cleanMd, fmt) : cleanMd;
    b.innerHTML = nextMd ? renderInlineMarkdownWithKatex(nextMd) : '';
  }
  if (targetBlocks.length > 1) {
    syncAllWordBlocksToMarkdown();
  } else {
    syncWordEditableToMarkdown(targetBlocks[0]);
  }
  const lineStartVal = Number(targetBlocks[0]?.dataset?.lineStart);
  if (Number.isFinite(lineStartVal)) {
    state.activeWordLineRange = {
      lineStart: lineStartVal,
      lineEnd: Number(targetBlocks[targetBlocks.length - 1]?.dataset?.lineEnd ?? lineStartVal),
      kind: targetBlocks[0]?.dataset?.blockKind || 'paragraph',
    };
  }
  applyWordStyleToSelection(fmt.styleKey || 'Normal');
  applyParagraphAlignment(fmt.align || 'left');
  showToast('Formato aplicado', 'success', 1800);
}

const CHART_PALETTES = {
  office: ['#2563eb', '#0ea5e9', '#10b981', '#6366f1', '#f59e0b', '#ec4899'],
  vibrant: ['#ef4444', '#f59e0b', '#10b981', '#3b82f6', '#8b5cf6', '#ec4899'],
  emerald: ['#059669', '#10b981', '#14b8a6', '#0ea5e9', '#0284c7', '#475569'],
  warm: ['#ea580c', '#f97316', '#f59e0b', '#dc2626', '#9a3412', '#64748b'],
};

const CHART_SAMPLES = {
  column: 'Trimestre, Ventas, Objetivo\nQ1, 48, 55\nQ2, 68, 62\nQ3, 57, 65\nQ4, 82, 75',
  bar: 'Región, Ingresos\nNorte, 84\nCentro, 69\nSur, 52\nEste, 91',
  pie: 'Segmento, Cuota\nEmpresas, 42\nEducación, 26\nPymes, 19\nHogar, 13',
  'scatter-points': 'X, Serie A, Serie B\n1.2, 24, 18\n2.5, 41, 32\n3.8, 36, 48\n5.1, 63, 55\n6.4, 72, 68\n7.8, 84, 74',
  'scatter-lines': 'Tiempo (s), Modelo A, Modelo B\n0, 10, 12\n2, 28, 22\n4, 46, 39\n6, 61, 58\n8, 79, 69\n10, 92, 83',
  bubbles: 'Producto, X, Y, Tamaño\nAlpha, 2.2, 48, 30\nBeta, 4.5, 72, 55\nGamma, 6.1, 35, 22\nDelta, 7.8, 81, 68\nEpsilon, 3.4, 62, 40',
  'bar-3d': 'Año, Rendimiento, Base\n2022, 42, 35\n2023, 58, 45\n2024, 74, 60\n2025, 89, 72',
};

const CHART_HINTS = {
  column: 'Columnas: Columna 1 = Categoría, Columnas 2..N = Series numéricas (CSV / Excel).',
  bar: 'Filas: Columna 1 = Categoría, Columnas 2..N = Valores horizontales (CSV / Excel).',
  pie: 'Circular: Columna 1 = Sector, Columna 2 = Valor numérico positivo.',
  'scatter-points': 'Dispersión puntos: Columna 1 = X numérica, Columnas 2..N = Valores Y.',
  'scatter-lines': 'Dispersión líneas: Columna 1 = X numérica, Columnas 2..N = Series Y.',
  bubbles: 'Burbujas: X, Y, Tamaño (o Etiqueta, X, Y, Tamaño).',
  'bar-3d': '3D Columnas: Columna 1 = Categoría, Columnas 2..N = Alturas 3D.',
};

function extractTablesFromMarkdown(md) {
  const lines = String(md || '').replace(/\r\n/g, '\n').split('\n');
  const tables = [];
  let i = 0;
  while (i < lines.length) {
    const ln = lines[i];
    if (ln.trim().startsWith('|') && i + 1 < lines.length && /^\s*\|?[\s:-]+\|/.test(lines[i + 1])) {
      const startLine = i;
      const rawRows = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        if (i !== startLine + 1) {
          const cells = lines[i]
            .trim()
            .replace(/^\|/, '')
            .replace(/\|$/, '')
            .split('|')
            .map((c) => c.replace(/\$/g, '').replace(/\*\*|\*/g, '').trim());
          rawRows.push(cells);
        }
        i++;
      }
      if (rawRows.length >= 2) {
        const csv = rawRows.map((r) => r.join(', ')).join('\n');
        const label = `Tabla (línea ${startLine + 1}): ${rawRows[0].slice(0, 3).join(' | ')} (${rawRows.length - 1} filas)`;
        tables.push({ label, csv, startLine });
      }
      continue;
    }
    i++;
  }
  return tables;
}

function parseChartDelimitedData(raw) {
  const lines = String(raw || '')
    .replace(/\r\n/g, '\n')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);
  if (!lines.length) return { headers: ['Categoría', 'Valor'], rows: [['A', '10'], ['B', '20']] };
  const sample = lines[0];
  const delim = sample.includes('\t')
    ? '\t'
    : (sample.match(/;/g)?.length || 0) > (sample.match(/,/g)?.length || 0)
      ? ';'
      : ',';
  const splitRow = (line) =>
    line.split(delim).map((c) => c.trim().replace(/^["']|["']$/g, ''));
  const all = lines.map(splitRow);
  const headers = all[0] || ['Categoría', 'Valor'];
  const rows = all.slice(1).filter((r) => r.some((c) => c !== ''));
  return { headers, rows };
}

function toChartNum(v) {
  const cleaned = String(v ?? '')
    .trim()
    .replace(/[%€$]/g, '')
    .replace(/\s+/g, '')
    .replace(',', '.');
  const n = parseFloat(cleaned);
  return Number.isFinite(n) ? n : NaN;
}

function shadeHexColor(hex, delta) {
  const h = String(hex || '#2563eb').replace('#', '');
  if (h.length !== 6) return hex;
  const clamp = (n) => Math.max(0, Math.min(255, n));
  const r = clamp(parseInt(h.slice(0, 2), 16) + delta);
  const g = clamp(parseInt(h.slice(2, 4), 16) + delta);
  const b = clamp(parseInt(h.slice(4, 6), 16) + delta);
  return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`;
}

function buildChartSvgMarkup({ type = 'column', title = 'Gráfica', dataText = '', paletteKey = 'office' } = {}) {
  const W = 480;
  const H = 270;
  const colors = CHART_PALETTES[paletteKey] || CHART_PALETTES.office;
  const { headers, rows } = parseChartDelimitedData(dataText || CHART_SAMPLES[type] || CHART_SAMPLES.column);
  const esc = (s) => escapeHtml(String(s ?? ''));
  const parts = [
    `<svg xmlns="http://www.w3.org/2000/svg" class="docx-shape" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">`,
    `<rect x="1" y="1" width="${W - 2}" height="${H - 2}" rx="8" ry="8" fill="#ffffff" stroke="#cbd5e1" stroke-width="1"/>`,
    `<text x="${W / 2}" y="24" text-anchor="middle" fill="#0f172a" font-family="Segoe UI, sans-serif" font-size="13.5" font-weight="600">${esc(title || 'Gráfica')}</text>`,
  ];

  const padL = 54;
  const padR = 24;
  const padT = 44;
  const padB = 46;
  const plotW = W - padL - padR;
  const plotH = H - padT - padB;

  const drawGridY = (maxV, minV = 0) => {
    const span = Math.max(1e-6, maxV - minV);
    for (let k = 0; k <= 4; k++) {
      const y = padT + plotH - (plotH * k) / 4;
      const val = minV + (span * k) / 4;
      const lbl = Math.abs(val) >= 10 || Number.isInteger(val) ? Math.round(val) : val.toFixed(1);
      parts.push(`<line x1="${padL}" y1="${y.toFixed(1)}" x2="${padL + plotW}" y2="${y.toFixed(1)}" stroke="${k === 0 ? '#64748b' : '#e2e8f0'}" stroke-width="${k === 0 ? 1.4 : 1}"${k === 0 ? '' : ' stroke-dasharray="4 3"'}/>`);
      parts.push(`<text x="${padL - 6}" y="${(y + 3.5).toFixed(1)}" text-anchor="end" fill="#64748b" font-family="Segoe UI, sans-serif" font-size="10">${lbl}</text>`);
    }
    parts.push(`<line x1="${padL}" y1="${padT}" x2="${padL}" y2="${padT + plotH}" stroke="#64748b" stroke-width="1.4"/>`);
  };

  if (type === 'pie') {
    const items = rows.map((r, i) => ({
      label: r[0] || `Ítem ${i + 1}`,
      val: Math.max(0, toChartNum(r[1]) || 0),
    })).filter((it) => it.val > 0);
    const total = items.reduce((acc, it) => acc + it.val, 0) || 1;
    const cx = 148;
    const cy = 148;
    const R = 86;
    let ang = -Math.PI / 2;
    items.forEach((it, idx) => {
      const frac = it.val / total;
      const da = frac * Math.PI * 2;
      const col = colors[idx % colors.length];
      if (frac >= 0.999) {
        parts.push(`<circle cx="${cx}" cy="${cy}" r="${R}" fill="${col}" stroke="#ffffff" stroke-width="1.5"/>`);
      } else {
        const x1 = cx + R * Math.cos(ang);
        const y1 = cy + R * Math.sin(ang);
        const x2 = cx + R * Math.cos(ang + da);
        const y2 = cy + R * Math.sin(ang + da);
        const large = da > Math.PI ? 1 : 0;
        parts.push(`<path d="M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${R} ${R} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z" fill="${col}" stroke="#ffffff" stroke-width="1.5"/>`);
      }
      const mid = ang + da / 2;
      if (frac >= 0.06) {
        const lx = cx + R * 0.62 * Math.cos(mid);
        const ly = cy + R * 0.62 * Math.sin(mid) + 3.5;
        parts.push(`<text x="${lx.toFixed(1)}" y="${ly.toFixed(1)}" text-anchor="middle" fill="#ffffff" font-family="Segoe UI, sans-serif" font-size="10.5" font-weight="600">${Math.round(frac * 100)}%</text>`);
      }
      const legY = 66 + idx * 24;
      if (legY < H - 16) {
        parts.push(`<rect x="272" y="${legY - 9}" width="11" height="11" rx="2" fill="${col}"/>`);
        parts.push(`<text x="290" y="${legY}" fill="#1e293b" font-family="Segoe UI, sans-serif" font-size="11">${esc(it.label)} (${it.val})</text>`);
      }
      ang += da;
    });
  } else if (type === 'bar') {
    const sCount = Math.max(1, headers.length - 1);
    const vals = rows.flatMap((r) => Array.from({ length: sCount }, (_, s) => Math.max(0, toChartNum(r[s + 1]) || 0)));
    const maxV = Math.max(10, ...vals) * 1.12;
    const hPadL = 86;
    const hPlotW = W - hPadL - 28;
    for (let k = 0; k <= 4; k++) {
      const x = hPadL + (hPlotW * k) / 4;
      const v = Math.round((maxV * k) / 4);
      parts.push(`<line x1="${x.toFixed(1)}" y1="${padT}" x2="${x.toFixed(1)}" y2="${padT + plotH}" stroke="${k === 0 ? '#64748b' : '#e2e8f0'}" stroke-width="${k === 0 ? 1.4 : 1}"${k === 0 ? '' : ' stroke-dasharray="4 3"'}/>`);
      parts.push(`<text x="${x.toFixed(1)}" y="${padT + plotH + 14}" text-anchor="middle" fill="#64748b" font-family="Segoe UI, sans-serif" font-size="10">${v}</text>`);
    }
    const catH = plotH / Math.max(1, rows.length);
    const barH = Math.max(8, Math.min(24, (catH - 8) / sCount));
    rows.forEach((r, ri) => {
      const cyBase = padT + ri * catH + (catH - barH * sCount) / 2;
      parts.push(`<text x="${hPadL - 8}" y="${(padT + ri * catH + catH / 2 + 3.5).toFixed(1)}" text-anchor="end" fill="#334155" font-family="Segoe UI, sans-serif" font-size="11">${esc(r[0] || '')}</text>`);
      for (let s = 0; s < sCount; s++) {
        const val = Math.max(0, toChartNum(r[s + 1]) || 0);
        const bw = (val / maxV) * hPlotW;
        const by = cyBase + s * (barH + 2);
        const col = colors[(sCount === 1 ? ri : s) % colors.length];
        parts.push(`<rect x="${hPadL}" y="${by.toFixed(1)}" width="${Math.max(2, bw).toFixed(1)}" height="${Math.max(4, barH - 2).toFixed(1)}" rx="3" fill="${col}"/>`);
        parts.push(`<text x="${(hPadL + bw + 5).toFixed(1)}" y="${(by + barH / 2 + 2.5).toFixed(1)}" fill="#1e293b" font-family="Segoe UI, sans-serif" font-size="10">${val}</text>`);
      }
    });
  } else if (type === 'scatter-points' || type === 'scatter-lines') {
    const sCount = Math.max(1, headers.length - 1);
    const ptsBySeries = Array.from({ length: sCount }, () => []);
    rows.forEach((r, idx) => {
      const xv = toChartNum(r[0]);
      const xNum = Number.isFinite(xv) ? xv : idx + 1;
      for (let s = 0; s < sCount; s++) {
        const yv = toChartNum(r[s + 1]);
        if (Number.isFinite(yv)) ptsBySeries[s].push({ x: xNum, y: yv });
      }
    });
    const allPts = ptsBySeries.flat();
    const xs = allPts.map((p) => p.x);
    const ys = allPts.map((p) => p.y);
    const minX = xs.length ? Math.min(...xs) : 0;
    const maxX = xs.length ? Math.max(...xs) : 10;
    const spanX = Math.max(1e-6, maxX - minX);
    const minY = ys.length ? Math.min(0, ...ys) : 0;
    const maxY = ys.length ? Math.max(10, ...ys) * 1.12 : 100;
    drawGridY(maxY, minY);
    for (let k = 0; k <= 4; k++) {
      const gx = padL + (plotW * k) / 4;
      const xv = minX + (spanX * k) / 4;
      parts.push(`<line x1="${gx.toFixed(1)}" y1="${padT}" x2="${gx.toFixed(1)}" y2="${padT + plotH}" stroke="#f1f5f9" stroke-width="1"/>`);
      parts.push(`<text x="${gx.toFixed(1)}" y="${padT + plotH + 15}" text-anchor="middle" fill="#64748b" font-family="Segoe UI, sans-serif" font-size="10">${Number.isInteger(xv) ? xv : xv.toFixed(1)}</text>`);
    }
    const spanY = Math.max(1e-6, maxY - minY);
    ptsBySeries.forEach((pts, s) => {
      const col = colors[s % colors.length];
      const coords = pts.map((p) => ({
        sx: padL + ((p.x - minX) / spanX) * plotW,
        sy: padT + plotH - ((p.y - minY) / spanY) * plotH,
        y: p.y,
      }));
      if (type === 'scatter-lines' && coords.length >= 2) {
        parts.push(`<polyline fill="none" stroke="${col}" stroke-width="2.2" points="${coords.map((c) => `${c.sx.toFixed(1)},${c.sy.toFixed(1)}`).join(' ')}"/>`);
      }
      coords.forEach((c) => {
        parts.push(`<circle cx="${c.sx.toFixed(1)}" cy="${c.sy.toFixed(1)}" r="4.2" fill="${col}" stroke="#ffffff" stroke-width="1.2"/>`);
      });
    });
  } else if (type === 'bubbles') {
    const hasLabel = Number.isNaN(toChartNum(rows[0]?.[0]));
    const bubbles = rows.map((r, i) => ({
      label: hasLabel ? r[0] || `B${i + 1}` : `B${i + 1}`,
      x: toChartNum(r[hasLabel ? 1 : 0]) || i + 1,
      y: toChartNum(r[hasLabel ? 2 : 1]) || 0,
      r: Math.max(1, toChartNum(r[hasLabel ? 3 : 2]) || 10),
    }));
    const minX = Math.min(...bubbles.map((b) => b.x)) - 1;
    const maxX = Math.max(...bubbles.map((b) => b.x)) + 1;
    const minY = Math.min(0, ...bubbles.map((b) => b.y));
    const maxY = Math.max(10, ...bubbles.map((b) => b.y)) * 1.18;
    const maxR = Math.max(1, ...bubbles.map((b) => b.r));
    drawGridY(maxY, minY);
    const spanX = Math.max(1e-6, maxX - minX);
    const spanY = Math.max(1e-6, maxY - minY);
    for (let k = 0; k <= 4; k++) {
      const gx = padL + (plotW * k) / 4;
      const xv = minX + (spanX * k) / 4;
      parts.push(`<text x="${gx.toFixed(1)}" y="${padT + plotH + 15}" text-anchor="middle" fill="#64748b" font-family="Segoe UI, sans-serif" font-size="10">${xv.toFixed(1)}</text>`);
    }
    bubbles.forEach((b, idx) => {
      const sx = padL + ((b.x - minX) / spanX) * plotW;
      const sy = padT + plotH - ((b.y - minY) / spanY) * plotH;
      const rad = 7 + Math.sqrt(b.r / maxR) * 19;
      const col = colors[idx % colors.length];
      parts.push(`<circle cx="${sx.toFixed(1)}" cy="${sy.toFixed(1)}" r="${rad.toFixed(1)}" fill="${col}" fill-opacity="0.65" stroke="${col}" stroke-width="1.6"/>`);
      parts.push(`<text x="${sx.toFixed(1)}" y="${(sy + 3).toFixed(1)}" text-anchor="middle" fill="#0f172a" font-family="Segoe UI, sans-serif" font-size="9.5" font-weight="600">${esc(b.label)}</text>`);
    });
  } else if (type === 'bar-3d') {
    const sCount = Math.max(1, headers.length - 1);
    const vals = rows.flatMap((r) => Array.from({ length: sCount }, (_, s) => Math.max(0, toChartNum(r[s + 1]) || 0)));
    const maxV = Math.max(10, ...vals) * 1.15;
    drawGridY(maxV, 0);
    const dx = 10;
    const dy = -8;
    parts.push(`<polygon points="${padL},${padT + plotH} ${padL + dx},${padT + plotH + dy} ${padL + plotW + dx},${padT + plotH + dy} ${padL + plotW},${padT + plotH}" fill="#e2e8f0" stroke="#94a3b8" stroke-width="0.9"/>`);
    const catW = plotW / Math.max(1, rows.length);
    const barW = Math.max(12, Math.min(38, (catW - 16) / sCount));
    rows.forEach((r, ri) => {
      const startX = padL + ri * catW + (catW - barW * sCount) / 2;
      parts.push(`<text x="${(padL + ri * catW + catW / 2).toFixed(1)}" y="${padT + plotH + 17}" text-anchor="middle" fill="#334155" font-family="Segoe UI, sans-serif" font-size="11">${esc(r[0] || '')}</text>`);
      for (let s = 0; s < sCount; s++) {
        const val = Math.max(0, toChartNum(r[s + 1]) || 0);
        const bh = Math.max(4, (val / maxV) * (plotH - 12));
        const bx = startX + s * (barW + 3);
        const by = padT + plotH - bh;
        const col = colors[(sCount === 1 ? ri : s) % colors.length];
        const topCol = shadeHexColor(col, 30);
        const sideCol = shadeHexColor(col, -32);
        parts.push(`<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" fill="${col}"/>`);
        parts.push(`<polygon points="${bx.toFixed(1)},${by.toFixed(1)} ${(bx + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + barW + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + barW).toFixed(1)},${by.toFixed(1)}" fill="${topCol}"/>`);
        parts.push(`<polygon points="${(bx + barW).toFixed(1)},${by.toFixed(1)} ${(bx + barW + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + barW + dx).toFixed(1)},${(by + bh + dy).toFixed(1)} ${(bx + barW).toFixed(1)},${(by + bh).toFixed(1)}" fill="${sideCol}"/>`);
        parts.push(`<text x="${(bx + barW / 2 + dx / 2).toFixed(1)}" y="${(by + dy - 4).toFixed(1)}" text-anchor="middle" fill="#1e293b" font-family="Segoe UI, sans-serif" font-size="10">${val}</text>`);
      }
    });
  } else {
    // Default: 'column' vertical bars
    const sCount = Math.max(1, headers.length - 1);
    const vals = rows.flatMap((r) => Array.from({ length: sCount }, (_, s) => Math.max(0, toChartNum(r[s + 1]) || 0)));
    const maxV = Math.max(10, ...vals) * 1.15;
    drawGridY(maxV, 0);
    const catW = plotW / Math.max(1, rows.length);
    const barW = Math.max(10, Math.min(44, (catW - 14) / sCount));
    rows.forEach((r, ri) => {
      const startX = padL + ri * catW + (catW - barW * sCount) / 2;
      parts.push(`<text x="${(padL + ri * catW + catW / 2).toFixed(1)}" y="${padT + plotH + 17}" text-anchor="middle" fill="#334155" font-family="Segoe UI, sans-serif" font-size="11">${esc(r[0] || '')}</text>`);
      for (let s = 0; s < sCount; s++) {
        const val = Math.max(0, toChartNum(r[s + 1]) || 0);
        const bh = Math.max(3, (val / maxV) * plotH);
        const bx = startX + s * (barW + 2);
        const by = padT + plotH - bh;
        const col = colors[(sCount === 1 ? ri : s) % colors.length];
        parts.push(`<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${col}"/>`);
        parts.push(`<text x="${(bx + barW / 2).toFixed(1)}" y="${(by - 4).toFixed(1)}" text-anchor="middle" fill="#1e293b" font-family="Segoe UI, sans-serif" font-size="10">${val}</text>`);
      }
    });
  }

  if (headers.length > 2 && type !== 'pie' && type !== 'bubbles') {
    const legItems = headers.slice(1, 4).map((h) => (String(h).length > 14 ? `${String(h).slice(0, 13)}…` : String(h)));
    const widths = legItems.map((lbl) => Math.max(54, lbl.length * 5.6 + 22));
    const totalLegW = widths.reduce((a, b) => a + b, 0);
    let lx = Math.max(padL, W - totalLegW - 12);
    legItems.forEach((lbl, s) => {
      parts.push(`<rect x="${lx.toFixed(1)}" y="31" width="9" height="9" rx="2" fill="${colors[s % colors.length]}"/>`);
      parts.push(`<text x="${(lx + 13).toFixed(1)}" y="39" fill="#475569" font-family="Segoe UI, sans-serif" font-size="9.5">${esc(lbl)}</text>`);
      lx += widths[s];
    });
  }

  parts.push('</svg>');
  return parts.join('');
}

function renderChartLivePreview() {
  if (!el.chartLivePreview) return;
  const svg = buildChartSvgMarkup({
    type: state.chartType || 'column',
    title: el.chartTitleInput?.value || 'Gráfica',
    dataText: el.chartDataInput?.value || '',
    paletteKey: el.chartPaletteSelect?.value || 'office',
  });
  el.chartLivePreview.innerHTML = svg;
}

function openChartModal() {
  if (!el.chartModal) return;
  const tables = extractTablesFromMarkdown(el.markdownEditor?.value || '');
  if (el.chartDocTableSelect) {
    el.chartDocTableSelect.innerHTML = tables.length
      ? tables.map((t, idx) => `<option value="${idx}">${escapeHtml(t.label)}</option>`).join('')
      : '<option value="">(Sin tablas en el documento)</option>';
  }
  if (el.chartDataInput && !el.chartDataInput.value.trim()) {
    const numericTbl = tables.find((t) => {
      const parsed = parseChartDelimitedData(t.csv);
      return parsed.rows.some((r) => r.slice(1).some((c) => Number.isFinite(toChartNum(c))));
    });
    el.chartDataInput.value = numericTbl?.csv || CHART_SAMPLES[state.chartType] || CHART_SAMPLES.column;
  }
  if (el.chartDataHint) el.chartDataHint.textContent = CHART_HINTS[state.chartType] || CHART_HINTS.column;
  el.chartTypeBtns?.forEach((b) => b.classList.toggle('active', b.dataset.chartType === state.chartType));
  el.chartModal.classList.remove('hidden');
  renderChartLivePreview();
}

function closeChartModal() {
  el.chartModal?.classList.add('hidden');
}

function serializeSelectedCellsToTsv(selCells) {
  const byRow = new Map();
  for (const c of selCells) {
    const r = Number(c.dataset.r || 0);
    const col = Number(c.dataset.c || 0);
    if (!byRow.has(r)) byRow.set(r, []);
    byRow.get(r).push({ col, text: domNodeToInlineMarkdown(c).replace(/\r?\n/g, ' ').trim() });
  }
  return Array.from(byRow.entries())
    .sort((a, b) => a[0] - b[0])
    .map(([, arr]) => arr.sort((x, y) => x.col - y.col).map((x) => x.text).join('\t'))
    .join('\n');
}

function parseTabularClipboardText(raw) {
  const text = String(raw || '').replace(/\r\n/g, '\n').trim();
  if (!text) return null;
  const lines = text.split('\n').filter((l) => l.trim().length > 0);
  if (!lines.length) return null;

  if (lines.length >= 2 && lines[0].trim().startsWith('|') && /^\s*\|?[\s:|-]+\|/.test(lines[1])) {
    const parsed = [];
    lines.forEach((ln, idx) => {
      if (idx === 1) return;
      parsed.push(ln.trim().replace(/^\|/, '').replace(/\|$/, '').split(/(?<!\\)\|/).map((c) => c.trim()));
    });
    return parsed.length ? parsed : null;
  }

  if (lines.some((l) => l.includes('\t'))) {
    return lines.map((l) => l.split('\t').map((c) => c.trim()));
  }
  return null;
}

function applyTabularPasteToWord(matrix, { tableWrap = null, startRow = 0, startCol = 0 } = {}) {
  if (!Array.isArray(matrix) || !matrix.length) return false;
  const pasteCols = Math.max(...matrix.map((r) => r.length), 1);

  if (tableWrap) {
    syncWordTableToMarkdown(tableWrap);
    const tStart = Number(tableWrap.dataset.lineStart);
    const tEnd = Number(tableWrap.dataset.lineEnd ?? tStart);
    const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
    const parseRow = (s) =>
      s.replace(/^\|/, '').replace(/\|$/, '').split(/(?<!\\)\|/).map((c) => c.trim() || ' ');
    const header = parseRow(lines[tStart] || '| Col 1 |');
    const body = [];
    for (let r = tStart + 2; r <= tEnd; r++) body.push(parseRow(lines[r] || ''));

    const neededCols = Math.max(header.length, startCol + pasteCols);
    while (header.length < neededCols) header.push(`Col ${header.length + 1}`);
    const totalRowsNeeded = startRow + matrix.length;
    while (1 + body.length < totalRowsNeeded) body.push(Array(neededCols).fill(' '));
    body.forEach((r) => { while (r.length < neededCols) r.push(' '); });

    matrix.forEach((mRow, dr) => {
      const targetR = startRow + dr;
      for (let dc = 0; dc < neededCols; dc++) {
        if (dc < mRow.length) {
          const val = (mRow[dc] ?? '').replace(/\|/g, '\\|').trim() || ' ';
          if (targetR === 0) header[startCol + dc] = val;
          else body[targetR - 1][startCol + dc] = val;
        }
      }
    });

    const sepRaw = lines[tStart + 1] || '';
    const nextAligns = sepRaw.replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim() || '---');
    while (nextAligns.length < neededCols) nextAligns.push('---');
    const nextTableLines = [
      `| ${header.slice(0, neededCols).join(' | ')} |`,
      `| ${nextAligns.slice(0, neededCols).join(' | ')} |`,
      ...body.map((r) => `| ${r.slice(0, neededCols).join(' | ')} |`),
    ];
    clearTableCellSelection();
    lines.splice(tStart, tEnd - tStart + 1, ...nextTableLines);
    el.markdownEditor.value = lines.join('\n');
    state.wordDirtyNeedsReindex = false;
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Datos pegados en la tabla', 'success', 1800);
    return true;
  }

  const hdr = Array.from({ length: pasteCols }, (_, c) => (matrix[0]?.[c] || `Col ${c + 1}`).replace(/\|/g, '\\|'));
  const sep = Array(pasteCols).fill('---');
  const bodyRows = (matrix.length > 1 ? matrix.slice(1) : [Array(pasteCols).fill(' ')]).map((r) =>
    Array.from({ length: pasteCols }, (_, c) => (r[c] || ' ').replace(/\|/g, '\\|'))
  );
  const mdTbl = [
    `| ${hdr.join(' | ')} |`,
    `| ${sep.join(' | ')} |`,
    ...bodyRows.map((r) => `| ${r.join(' | ')} |`),
  ].join('\n');
  insertMarkdownSnippetAtActiveCursor(mdTbl, { mode: 'block' });
  showToast('Tabla pegada desde el portapapeles', 'success', 2000);
  return true;
}

async function handleClipboardCopy({ cut = false } = {}) {
  const selCells = getSelectedTableCells();
  if (selCells.length > 0) {
    const tsv = serializeSelectedCellsToTsv(selCells);
    state.lastTableClipboard = tsv;
    let clipWriteOk = false;
    try {
      await navigator.clipboard.writeText(tsv);
      clipWriteOk = true;
    } catch {}
    state.lastTableClipOk = clipWriteOk;
    if (cut) {
      const tw = selCells[0].closest('.word-table-wrap');
      selCells.forEach((c) => (c.innerHTML = ''));
      if (tw) syncWordTableToMarkdown(tw);
      recordHistorySnapshot({ immediate: true });
    }
    showToast(cut ? 'Datos de tabla cortados al portapapeles' : 'Datos de tabla copiados al portapapeles', 'success', 1800);
    return;
  }

  const ta = el.markdownEditor;
  const mdStart = ta === document.activeElement ? ta.selectionStart ?? 0 : state.savedMdSelection?.start ?? 0;
  const mdEnd = ta === document.activeElement ? ta.selectionEnd ?? 0 : state.savedMdSelection?.end ?? 0;
  if (state.lastEditorSide === 'markdown' && mdEnd > mdStart) {
    const text = ta.value.slice(mdStart, mdEnd);
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      document.execCommand('copy');
    }
    if (cut) {
      ta.value = ta.value.slice(0, mdStart) + ta.value.slice(mdEnd);
      ta.focus();
      ta.setSelectionRange(mdStart, mdStart);
      state.savedMdSelection = { start: mdStart, end: mdStart };
      updateEditorAndPreview({ immediateHistory: true });
    }
    showToast(cut ? 'Texto cortado' : 'Texto copiado', 'success', 1800);
    return;
  }

  let range = null;
  const liveSel = window.getSelection();
  if (liveSel && liveSel.rangeCount > 0 && !liveSel.isCollapsed && el.wordPreview?.contains(liveSel.getRangeAt(0).commonAncestorContainer)) {
    range = liveSel.getRangeAt(0);
  } else if (state.savedWordRange && el.wordPreview?.contains(state.savedWordRange.commonAncestorContainer) && !state.savedWordRange.collapsed) {
    range = state.savedWordRange;
  }
  if (!range) {
    showToast('Selecciona texto o celdas primero', 'info', 2000);
    return;
  }
  const text = range.toString();
  try {
    await navigator.clipboard.writeText(text);
  } catch {
    document.execCommand('copy');
  }
  if (cut) {
    const container =
      (range.commonAncestorContainer.nodeType === Node.TEXT_NODE
        ? range.commonAncestorContainer.parentElement
        : range.commonAncestorContainer)?.closest?.('.word-editable-text, .word-table th, .word-table td');
    range.deleteContents();
    if (container?.closest('.word-table')) {
      syncWordTableToMarkdown(container.closest('.word-table-wrap'));
    } else if (container) {
      syncWordEditableToMarkdown(container);
    } else {
      syncAllWordBlocksToMarkdown();
    }
    recordHistorySnapshot({ immediate: true });
  }
  showToast(cut ? 'Selección cortada al portapapeles' : 'Selección copiada al portapapeles', 'success', 1800);
}

async function handleClipboardPaste() {
  let text = '';
  try {
    text = await navigator.clipboard.readText();
  } catch {}
  if ((!text || (state.lastTableClipboard && !state.lastTableClipOk)) && state.lastTableClipboard) {
    text = state.lastTableClipboard;
  }
  if (!text) {
    showToast('Permiso de lectura bloqueado por el navegador: pulsa Ctrl+V para pegar.', 'info', 3600);
    return;
  }
  const norm = text.replace(/\r\n/g, '\n');

  if (document.activeElement === el.markdownEditor || (state.lastEditorSide === 'markdown' && !state.tableSelection)) {
    const matrix = parseTabularClipboardText(norm);
    if (matrix && norm.includes('\t')) {
      const pasteCols = Math.max(...matrix.map((r) => r.length), 1);
      const hdr = Array.from({ length: pasteCols }, (_, c) => (matrix[0]?.[c] || `Col ${c + 1}`).replace(/\|/g, '\\|'));
      const mdTbl = [
        `| ${hdr.join(' | ')} |`,
        `| ${Array(pasteCols).fill('---').join(' | ')} |`,
        ...matrix.slice(1).map((r) => `| ${Array.from({ length: pasteCols }, (_, c) => (r[c] || ' ').replace(/\|/g, '\\|')).join(' | ')} |`),
      ].join('\n');
      insertMarkdownSnippetAtActiveCursor(mdTbl, { mode: 'block' });
      showToast('Tabla pegada en Markdown', 'success', 1800);
      return;
    }
    insertAtCursor(el.markdownEditor, norm);
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Pegado en Markdown', 'success', 1600);
    return;
  }

  const sel = state.tableSelection;
  const tabMatrix = parseTabularClipboardText(norm);
  if (tabMatrix) {
    const savedStart = state.savedWordRange?.startContainer
      ? (state.savedWordRange.startContainer.nodeType === Node.TEXT_NODE
          ? state.savedWordRange.startContainer.parentElement
          : state.savedWordRange.startContainer)
      : null;
    const activePara =
      document.activeElement?.closest?.('#wordPreview .word-editable-text') ||
      savedStart?.closest?.('#wordPreview .word-editable-text');
    const activeCell =
      document.activeElement?.closest?.('.word-table th[data-r], .word-table td[data-r]') ||
      savedStart?.closest?.('.word-table th[data-r], .word-table td[data-r]');
    if (activePara && !activePara.closest('.word-table-wrap')) {
      clearTableCellSelection();
      applyTabularPasteToWord(tabMatrix);
      return;
    }
    if (sel?.tableWrap) {
      const sRow = sel.rows.size ? Math.min(...sel.rows) : 0;
      const sCol = sel.cols.size ? Math.min(...sel.cols) : 0;
      applyTabularPasteToWord(tabMatrix, { tableWrap: sel.tableWrap, startRow: sRow, startCol: sCol });
      return;
    }
    if (activeCell) {
      applyTabularPasteToWord(tabMatrix, {
        tableWrap: activeCell.closest('.word-table-wrap'),
        startRow: Number(activeCell.dataset.r || 0),
        startCol: Number(activeCell.dataset.c || 0),
      });
      return;
    }
    applyTabularPasteToWord(tabMatrix);
    return;
  }

  const targetNode =
    document.activeElement?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td') ||
    (state.savedWordRange?.startContainer?.nodeType === Node.TEXT_NODE
      ? state.savedWordRange.startContainer.parentElement
      : state.savedWordRange?.startContainer)?.closest?.('#wordPreview .word-editable-text, #wordPreview .word-table th, #wordPreview .word-table td') ||
    (state.activeWordLineRange ? el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${state.activeWordLineRange.lineStart}"]`) : null);

  if (targetNode) {
    targetNode.focus();
    if (state.savedWordRange && targetNode.contains(state.savedWordRange.commonAncestorContainer)) {
      const s = window.getSelection();
      s?.removeAllRanges();
      s?.addRange(state.savedWordRange);
    }
    if (targetNode.closest('.word-table')) {
      document.execCommand('insertText', false, norm.replace(/\n+/g, ' '));
      syncWordTableToMarkdown(targetNode.closest('.word-table-wrap'));
      recordHistorySnapshot({ immediate: true });
    } else {
      const parts = norm.split('\n');
      document.execCommand('insertText', false, parts[0]);
      syncWordEditableToMarkdown(targetNode);
      if (parts.length > 1) {
        const lineEnd = Number(targetNode.dataset.lineEnd ?? targetNode.dataset.lineStart);
        const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
        const extra = [];
        for (let i = 1; i < parts.length; i++) if (parts[i].trim()) extra.push('', parts[i]);
        if (extra.length) {
          lines.splice(lineEnd + 1, 0, ...extra);
          el.markdownEditor.value = lines.join('\n');
          updateEditorAndPreview({ immediateHistory: true });
        }
      } else {
        recordHistorySnapshot({ immediate: true });
      }
    }
    showToast('Pegado en Word', 'success', 1600);
    return;
  }

  insertAtCursor(el.markdownEditor, norm);
  updateEditorAndPreview({ immediateHistory: true });
}

function getTargetLineIndicesForParagraphTool() {
  const selWordBlocks = getSelectedWordTextBlocks();
  if (document.activeElement !== el.markdownEditor) {
    let targets = selWordBlocks;
    if (!targets.length && state.activeWordLineRange) {
      const fb = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${state.activeWordLineRange.lineStart}"]`);
      if (fb) targets = [fb];
    }
    if (targets.length > 0) {
      const idxs = new Set();
      for (const n of targets) {
        const ls = Number(n.dataset.lineStart);
        const le = Number(n.dataset.lineEnd ?? ls);
        for (let k = ls; k <= le; k++) idxs.add(k);
      }
      return { fromWord: true, indices: Array.from(idxs).sort((a, b) => a - b) };
    }
  }
  const ta = el.markdownEditor;
  const val = (ta.value || '').replace(/\r\n/g, '\n');
  const lines = val.split('\n');
  const s = Math.min(ta.selectionStart ?? 0, val.length);
  const e = Math.min(ta.selectionEnd ?? s, val.length);
  const startLine = val.slice(0, s).split('\n').length - 1;
  const endLine = val.slice(0, e).split('\n').length - 1;
  const idxs = [];
  for (let k = startLine; k <= endLine && k < lines.length; k++) idxs.push(k);
  return { fromWord: false, indices: idxs };
}

function applyParagraphLineTransform(transformFn) {
  const { fromWord, indices } = getTargetLineIndicesForParagraphTool();
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  if (!indices.length) return;
  for (const idx of indices) {
    if (idx >= 0 && idx < lines.length) {
      lines[idx] = transformFn(lines[idx], idx);
    }
  }
  el.markdownEditor.value = lines.join('\n');
  updateEditorAndPreview({ immediateHistory: true });
  if (fromWord) {
    const firstNode = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${indices[0]}"]`);
    firstNode?.focus();
  }
}

function toggleChecklistOnSelection() {
  applyParagraphLineTransform((ln) => {
    const taskM = ln.match(/^(\s*)[-*+]\s+\[[ xX]\]\s+(.*)$/);
    if (taskM) return `${taskM[1]}${taskM[2]}`;
    const clean = ln.replace(/^(\s*)(?:[-*+]\s+|\d+[.)]\s+|>\s+|#{1,4}\s+)/, '$1');
    const ind = clean.match(/^(\s*)/)?.[1] || '';
    return `${ind}- [ ] ${clean.trimStart() || 'Tarea'}`;
  });
}

function adjustIndentSelection(delta) {
  applyParagraphLineTransform((ln) => {
    const m = ln.match(/^(\s*)(.*)$/);
    const spaces = (m?.[1] || '').length;
    const level = Math.min(3, Math.floor(spaces / 2));
    const nextLevel = Math.max(0, Math.min(3, level + delta));
    return `${'  '.repeat(nextLevel)}${(m?.[2] || '').trimStart()}`;
  });
}

function toggleBlockquoteSelection() {
  applyParagraphLineTransform((ln) => {
    const tr = ln.trim();
    if (/^>\s?/.test(tr)) return tr.replace(/^>\s?/, '');
    const clean = tr.replace(/^(?:[-*+]\s+(?:\[[ xX]\]\s+)?|\d+[.)]\s+|#{1,4}\s+)/, '');
    return `> ${clean || 'Cita destacada'}`;
  });
}

function applyParagraphAlignment(align) {
  // If inside a table selection or cell, apply alignment to that table column
  const selCells = getSelectedTableCells();
  const activeCell = document.activeElement?.closest?.('.word-table th[data-c], .word-table td[data-c]');
  const cellTarget = selCells[0] || activeCell;
  if (cellTarget && document.activeElement !== el.markdownEditor && align !== 'justify') {
    const tw = cellTarget.closest('.word-table-wrap');
    if (tw) {
      setWordTableColumnAlignment(tw, Number(cellTarget.dataset.c || 0), align);
      return;
    }
  }

  applyParagraphLineTransform((ln) => {
    if (!ln.trim()) return ln;
    const { text, styleKey } = parseStyleAttr(ln);
    const tokens = [];
    if (styleKey && styleKey !== 'Normal' && !/^Titulo[1-4](?:-Num)?$/.test(styleKey) && styleKey !== 'Parrafo-lista' && styleKey !== 'Parrafo-numerado') {
      tokens.push(`.${styleKey}`);
    } else if (/\{\.([A-Za-z0-9_-]+)/.test(ln) && styleKey) {
      tokens.push(`.${styleKey}`);
    }
    if (align && align !== 'left') {
      tokens.push(`.align-${align}`);
    }
    return tokens.length ? `${text} {${tokens.join(' ')}}` : text;
  });
}

function toggleImageBase64AtLine(lineIdx) {
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  const ln = lines[lineIdx];
  if (!ln) return;
  const m = ln.match(/^!\[([^\]]*)\]\(([^)]+)\)(.*)$/);
  if (!m) return;
  const alt = m[1];
  const src = m[2].trim();
  const rest = m[3] || '';

  if (src.startsWith('data:image/')) {
    const b64M = src.match(/^data:image\/([^;]+);base64,(.+)$/i);
    if (!b64M) return;
    const ext = b64M[1].toLowerCase().replace('jpeg', 'jpg').replace('svg+xml', 'svg');
    const binStr = atob(b64M[2]);
    const bytes = new Uint8Array(binStr.length);
    for (let k = 0; k < binStr.length; k++) bytes[k] = binStr.charCodeAt(k);
    const key = `media/emb_${state.mediaCounter++}.${ext}`;
    state.mediaStore[key] = { bytes, ext, dataUrl: src };
    lines[lineIdx] = `![${alt}](${key})${rest}`;
    el.markdownEditor.value = lines.join('\n');
    refreshAssetsDrawer();
    updateEditorAndPreview({ immediateHistory: true });
    showToast(`Imagen extraída a ${key}`, 'success');
    return;
  }

  const asset = state.mediaStore[src];
  if (asset?.dataUrl) {
    lines[lineIdx] = `![${alt}](${asset.dataUrl})${rest}`;
    el.markdownEditor.value = lines.join('\n');
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Imagen convertida a Base64 en Markdown', 'success');
  } else {
    showToast('La imagen no está en almacenamiento local para convertir a Base64', 'info');
  }
}

async function convertSvgToPngBase64AtLine(lineIdx) {
  const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
  let start = lineIdx;
  while (start > 0 && !/<svg\b/i.test(lines[start])) start--;
  let end = start;
  while (end + 1 < lines.length && !/<\/svg>/i.test(lines[end])) end++;
  const svgMarkup = lines.slice(start, end + 1).join('\n');
  if (!/<svg\b/i.test(svgMarkup)) return;
  try {
    const { bytes } = await svgMarkupToPngBytes(svgMarkup);
    const dataUrl = readBytesToDataUrl(bytes, 'png');
    lines.splice(start, end - start + 1, `![shape](${dataUrl}) {.Imagen}`);
    el.markdownEditor.value = lines.join('\n');
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Shape SVG convertido a imagen PNG Base64', 'success');
  } catch (err) {
    showToast(`Error convirtiendo SVG a PNG: ${err.message}`, 'error');
  }
}

const COMMAND_PALETTE_ITEMS = [
  { label: 'Abrir archivo (.docx / .pdf / .md / .zip)', shortcut: '', run: () => el.fileInput?.click() },
  { label: 'Nuevo documento en pestaña nueva', shortcut: '', run: () => el.btnNewDocTab?.click() },
  { label: 'Exportar a Word (.docx)', shortcut: '', run: () => el.btnExportDocx?.click() },
  { label: 'Exportar a Web independiente (.html)', shortcut: '', run: () => el.btnExportHtml?.click() },
  { label: 'Exportar Markdown con imágenes embebidas (.md)', shortcut: '', run: () => el.btnExportMdStandalone?.click() },
  { label: 'Exportar Markdown canónico estándar (.md)', shortcut: '', run: () => el.btnExportMdCanonical?.click() },
  { label: 'Copiar Markdown canónico al portapapeles', shortcut: '', run: () => el.btnCopyMdCanonical?.click() },
  { label: 'Exportar paquete ZIP (.md + media)', shortcut: '', run: () => el.btnExportZip?.click() },
  { label: 'Exportar PDF (Fiel a vista Word)', shortcut: 'Ctrl+P', run: () => el.btnPrint?.click() },
  { label: 'Alternar tema (Claro / Sepia / Oscuro)', shortcut: '', run: () => el.btnThemeToggle?.click() },
  { label: 'Abrir / Cerrar Editor de Ecuaciones', shortcut: 'Ctrl+E', run: () => toggleEquationEditor() },
  { label: 'Mostrar panel de Estilos Word', shortcut: '', run: () => { setSidePaneTab('styles'); setStylesPaneOpen(true); } },
  { label: 'Mostrar panel de Índice / Esquema', shortcut: '', run: () => { setSidePaneTab('outline'); setStylesPaneOpen(true); } },
  { label: 'Mostrar panel de Comentarios de revisión', shortcut: '', run: () => { setSidePaneTab('comments'); setStylesPaneOpen(true); } },
  { label: 'Mostrar Historial de versiones (IndexedDB)', shortcut: '', run: () => { setSidePaneTab('history'); setStylesPaneOpen(true); } },
  { label: 'Expandir todas las secciones contraídas', shortcut: '', run: () => { state.collapsedHeadings.clear(); updateEditorAndPreview({ skipHistory: true }); } },
  { label: 'Insertar Tabla de Contenidos ([TOC])', shortcut: '', run: () => insertSpecialBlockTool('toc') },
  { label: 'Insertar Salto de Página (___)', shortcut: '', run: () => insertSpecialBlockTool('pagebreak') },
  { label: 'Insertar Salto de Sección Word (***)', shortcut: '', run: () => insertSpecialBlockTool('sectionbreak') },
  { label: 'Insertar Nota al Pie ([^n])', shortcut: '', run: () => insertSpecialBlockTool('footnote') },
  { label: 'Añadir Comentario de Revisión', shortcut: '', run: () => insertSpecialBlockTool('comment') },
  { label: 'Alternar sincronización de scroll Word ↔ MD', shortcut: '', run: () => { if (el.chkSyncScroll) { el.chkSyncScroll.checked = !el.chkSyncScroll.checked; } } },
  { label: 'Insertar tabla editable', shortcut: '', run: () => el.btnInsertTable?.click() },
  { label: 'Insertar forma vectorial SVG', shortcut: '', run: () => el.btnOpenShapeModal?.click() },
  { label: 'Insertar línea horizontal (---)', shortcut: '', run: () => insertMarkdownSnippetAtActiveCursor('---', { mode: 'block' }) },
  { label: 'Buscar y reemplazar', shortcut: 'Ctrl+F', run: () => el.btnToggleFind?.click() },
  { label: 'Restablecer Zoom a 100%', shortcut: '', run: () => applyWordZoom(100) },
  { label: 'Deshacer cambio', shortcut: 'Ctrl+Z', run: () => performUndo() },
  { label: 'Rehacer cambio', shortcut: 'Ctrl+Y', run: () => performRedo() },
];

function closeCommandPalette() {
  el.cmdPaletteModal?.classList.add('hidden');
}

function renderCommandPaletteList(query = '') {
  if (!el.cmdPaletteList) return;
  const q = foldSearchText(query);
  const matches = COMMAND_PALETTE_ITEMS.filter((c) => foldSearchText(c.label).includes(q));
  state.cmdPaletteMatches = matches;
  state.cmdPaletteActiveIdx = Math.min(state.cmdPaletteActiveIdx, Math.max(0, matches.length - 1));
  if (!matches.length) {
    el.cmdPaletteList.innerHTML = '<div style="padding:14px;text-align:center;color:var(--text-muted);font-size:12px;">Sin comandos coincidentes.</div>';
    return;
  }
  el.cmdPaletteList.innerHTML = matches
    .map(
      (c, idx) => `
      <button type="button" class="cmd-item${idx === state.cmdPaletteActiveIdx ? ' active' : ''}" data-cmd-idx="${idx}">
        <span>${escapeHtml(c.label)}</span>
        ${c.shortcut ? `<span class="cmd-shortcut">${escapeHtml(c.shortcut)}</span>` : ''}
      </button>`
    )
    .join('');
}

function openCommandPalette() {
  if (!el.cmdPaletteModal) return;
  state.cmdPaletteActiveIdx = 0;
  el.cmdPaletteModal.classList.remove('hidden');
  if (el.cmdPaletteInput) {
    el.cmdPaletteInput.value = '';
    renderCommandPaletteList('');
    setTimeout(() => el.cmdPaletteInput?.focus(), 10);
  }
}

function htmlClipboardToMarkdown(htmlStr) {
  if (!htmlStr) return '';
  try {
    const doc = new DOMParser().parseFromString(htmlStr, 'text/html');
    const clean = (s) => String(s || '').replace(/\u00A0/g, ' ').replace(/[ \t]+/g, ' ');
    const convInline = (node) => {
      if (!node) return '';
      if (node.nodeType === Node.TEXT_NODE) return clean(node.nodeValue || '');
      if (node.nodeType !== Node.ELEMENT_NODE) return '';
      const tag = node.tagName;
      if (tag === 'BR') return '  \n';
      if (tag === 'SCRIPT' || tag === 'STYLE') return '';
      const inner = Array.from(node.childNodes).map(convInline).join('');
      if (tag === 'STRONG' || tag === 'B') return inner.trim() ? `**${inner.trim()}**` : '';
      if (tag === 'EM' || tag === 'I') return inner.trim() ? `*${inner.trim()}*` : '';
      if (tag === 'U') return inner.trim() ? `<u>${inner.trim()}</u>` : '';
      if (tag === 'S' || tag === 'DEL' || tag === 'STRIKE') return inner.trim() ? `~~${inner.trim()}~~` : '';
      if (tag === 'SUB') return inner.trim() ? `<sub>${inner.trim()}</sub>` : '';
      if (tag === 'SUP') return inner.trim() ? `<sup>${inner.trim()}</sup>` : '';
      if (tag === 'CODE') return inner.trim() ? `\`${inner.trim()}\`` : '';
      if (tag === 'A') {
        const href = node.getAttribute('href') || '';
        return href ? `[${inner.trim() || href}](${href})` : inner;
      }
      return inner;
    };
    const blocks = [];
    const walkBlock = (node) => {
      if (!node) return;
      if (node.nodeType === Node.TEXT_NODE) {
        const t = clean(node.nodeValue).trim();
        if (t) blocks.push(t);
        return;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) return;
      const tag = node.tagName;
      if (/^H[1-6]$/.test(tag)) {
        const lvl = Number(tag[1]);
        const txt = convInline(node).trim();
        if (txt) blocks.push(`${'#'.repeat(lvl)} ${txt}`);
      } else if (tag === 'PRE') {
        blocks.push(`\`\`\`\n${node.textContent || ''}\n\`\`\``);
      } else if (tag === 'BLOCKQUOTE') {
        const txt = convInline(node).trim();
        if (txt) blocks.push(txt.split('\n').map((l) => `> ${l}`).join('\n'));
      } else if (tag === 'UL' || tag === 'OL') {
        const items = Array.from(node.children).filter((c) => c.tagName === 'LI');
        const listLines = items.map((li, idx) => `${tag === 'OL' ? `${idx + 1}.` : '-'} ${convInline(li).trim()}`);
        if (listLines.length) blocks.push(listLines.join('\n'));
      } else if (tag === 'TABLE') {
        const trs = Array.from(node.querySelectorAll('tr'));
        if (trs.length) {
          const rows = trs.map((tr) =>
            Array.from(tr.querySelectorAll('th, td')).map((c) => convInline(c).replace(/\|/g, '\\|').trim() || ' ')
          );
          const cols = Math.max(...rows.map((r) => r.length), 1);
          const normRow = (r) => {
            const copy = [...r];
            while (copy.length < cols) copy.push(' ');
            return `| ${copy.slice(0, cols).join(' | ')} |`;
          };
          const sep = `| ${Array(cols).fill('---').join(' | ')} |`;
          blocks.push([normRow(rows[0]), sep, ...rows.slice(1).map(normRow)].join('\n'));
        }
      } else if (tag === 'P' || tag === 'DIV' || tag === 'SECTION' || tag === 'ARTICLE') {
        const hasNestedBlock = Array.from(node.children).some((ch) =>
          /^(H[1-6]|P|DIV|UL|OL|TABLE|PRE|BLOCKQUOTE)$/.test(ch.tagName)
        );
        if (hasNestedBlock) {
          Array.from(node.childNodes).forEach(walkBlock);
        } else {
          const txt = convInline(node).trim();
          if (txt) blocks.push(txt);
        }
      } else if (tag === 'HR') {
        blocks.push('---');
      } else {
        Array.from(node.childNodes).forEach(walkBlock);
      }
    };
    Array.from(doc.body.childNodes).forEach(walkBlock);
    return blocks.join('\n\n');
  } catch {
    return '';
  }
}

function initEvents() {
  applyTheme(state.theme);
  applyWordZoom(state.zoom);
  const THEME_ORDER = ['light', 'sepia', 'dark'];
  el.btnThemeToggle.addEventListener('click', () => {
    const idx = THEME_ORDER.indexOf(state.theme);
    state.theme = THEME_ORDER[(idx + 1) % THEME_ORDER.length];
    applyTheme(state.theme);
    localStorage.setItem('docxmd_theme', state.theme);
  });

  // Zoom controls
  el.btnZoomOut?.addEventListener('click', () => applyWordZoom(state.zoom - 10));
  el.btnZoomIn?.addEventListener('click', () => applyWordZoom(state.zoom + 10));
  el.btnZoomReset?.addEventListener('click', () => applyWordZoom(100));
  el.zoomSlider?.addEventListener('input', () => applyWordZoom(el.zoomSlider.value));

  // Multi-document tab strip
  el.btnNewDocTab?.addEventListener('click', () => {
    openDocumentInNewOrCurrentTab({
      docName: `documento_${state.tabCounter}`,
      markdown: '# Nuevo documento {.Titulo}\n\nEscribe aquí o pulsa `/` para insertar bloques, estilos, tablas o ecuaciones.\n',
      mediaStore: {},
      preservedDrawings: {},
      forceNewTab: true,
    });
    el.wordPreview?.querySelector('.word-editable-text')?.focus();
  });

  // Command palette (Ctrl+Shift+P)
  el.btnCmdPalette?.addEventListener('click', openCommandPalette);
  el.btnCloseCmdPalette?.addEventListener('click', closeCommandPalette);
  el.cmdPaletteModal?.addEventListener('click', (e) => {
    if (e.target === el.cmdPaletteModal) closeCommandPalette();
  });
  el.cmdPaletteInput?.addEventListener('input', () => {
    state.cmdPaletteActiveIdx = 0;
    renderCommandPaletteList(el.cmdPaletteInput.value);
  });
  el.cmdPaletteInput?.addEventListener('keydown', (e) => {
    const matches = state.cmdPaletteMatches || [];
    if (e.key === 'ArrowDown' && matches.length) {
      e.preventDefault();
      state.cmdPaletteActiveIdx = (state.cmdPaletteActiveIdx + 1) % matches.length;
      renderCommandPaletteList(el.cmdPaletteInput.value);
    } else if (e.key === 'ArrowUp' && matches.length) {
      e.preventDefault();
      state.cmdPaletteActiveIdx = (state.cmdPaletteActiveIdx - 1 + matches.length) % matches.length;
      renderCommandPaletteList(el.cmdPaletteInput.value);
    } else if (e.key === 'Enter' && matches.length) {
      e.preventDefault();
      const cmd = matches[state.cmdPaletteActiveIdx] || matches[0];
      closeCommandPalette();
      cmd?.run?.();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      closeCommandPalette();
    }
  });
  el.cmdPaletteList?.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-cmd-idx]');
    if (!btn) return;
    const cmd = state.cmdPaletteMatches?.[Number(btn.dataset.cmdIdx)];
    closeCommandPalette();
    cmd?.run?.();
  });

  // Slash & Context menu clicks + outside click dismiss
  el.slashMenu?.addEventListener('mousedown', (e) => e.preventDefault());
  el.slashMenu?.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-slash-id]');
    if (btn) applySlashCommand(btn.dataset.slashId);
  });
  document.addEventListener('click', (e) => {
    if (el.ctxMenu && !el.ctxMenu.classList.contains('hidden') && !e.target.closest('#ctxMenu')) {
      hideContextMenu();
    }
    if (el.slashMenu && !el.slashMenu.classList.contains('hidden') && !e.target.closest('#slashMenu')) {
      closeSlashMenu();
    }
  });

  el.fileInput.addEventListener('change', async (e) => {
    const f = e.target.files?.[0];
    if (f) await handleOpenFile(f);
    e.target.value = '';
  });

  el.imageInsertInput.addEventListener('change', async (e) => {
    const f = e.target.files?.[0];
    if (f) {
      const key = await addImageFileToStore(f, f.name);
      insertMarkdownSnippetAtActiveCursor(`![${f.name}](${key}) {.Imagen}`, { mode: 'block' });
      showToast(`Imagen insertada (${key})`, 'success');
    }
    e.target.value = '';
  });

  // Ribbon tab switching, Word/Excel collapse/pin gizmo & Word Styles gallery arrows
  let ribbonCollapsed = localStorage.getItem('docxmd_ribbon_collapsed') === '1';
  const applyRibbonCollapsedState = (collapsed, { flyout = false } = {}) => {
    ribbonCollapsed = Boolean(collapsed);
    localStorage.setItem('docxmd_ribbon_collapsed', ribbonCollapsed ? '1' : '0');
    el.ribbonShell?.classList.toggle('is-collapsed', ribbonCollapsed);
    el.ribbonShell?.classList.toggle('is-flyout-open', ribbonCollapsed && flyout);
    if (el.btnToggleRibbonCollapse) {
      el.btnToggleRibbonCollapse.textContent = ribbonCollapsed ? '📌' : '⌃';
      el.btnToggleRibbonCollapse.title = ribbonCollapsed
        ? 'Fijar cinta de opciones expandida (Ctrl+F1)'
        : 'Contraer cinta de opciones para maximizar el área (Ctrl+F1)';
      el.btnToggleRibbonCollapse.setAttribute('aria-expanded', String(!ribbonCollapsed));
      el.btnToggleRibbonCollapse.classList.toggle('active', ribbonCollapsed);
    }
  };
  applyRibbonCollapsedState(ribbonCollapsed);

  el.btnToggleRibbonCollapse?.addEventListener('click', () => {
    applyRibbonCollapsedState(!ribbonCollapsed, { flyout: false });
  });

  el.btnTabsScrollLeft?.addEventListener('click', () => {
    el.docTabsBar?.scrollBy({ left: -140, behavior: 'smooth' });
  });
  el.btnTabsScrollRight?.addEventListener('click', () => {
    el.docTabsBar?.scrollBy({ left: 140, behavior: 'smooth' });
  });
  if (typeof ResizeObserver !== 'undefined' && el.docTabsBar) {
    const tabsRo = new ResizeObserver(() => updateTabsScrollButtons());
    tabsRo.observe(el.docTabsBar);
  }

  const closeExportMenus = () => {
    [
      el.headerExportMenu,
      el.ribbonExportMenu,
      el.alignDropdownMenu,
      el.textColorDropdownMenu,
      el.marginsMenu,
      el.orientationMenu,
      el.sizeMenu,
      el.columnsMenu,
      el.headerFooterMenu,
      el.moreBlocksMenu,
    ].forEach((m) => m?.classList.add('hidden'));
    [
      el.btnHeaderExportMenu,
      el.btnRibbonExportMenu,
      el.btnAlignDropdown,
      el.btnTextColorDropdown,
      el.btnPageMargins,
      el.btnPageOrientation,
      el.btnPageSize,
      el.btnPageColumns,
      el.btnHeaderFooterMenu,
      el.btnMoreBlocksMenu,
    ].forEach((b) => b?.setAttribute('aria-expanded', 'false'));
  };

  const toggleExportMenu = (btn, menu, { preferUp = false } = {}) => {
    if (!btn || !menu) return;
    const willOpen = menu.classList.contains('hidden');
    closeExportMenus();
    if (!willOpen) return;
    const r = btn.getBoundingClientRect();
    menu.classList.remove('hidden');
    const mh = menu.offsetHeight || 130;
    const mw = menu.offsetWidth || 215;
    const topPos = preferUp || r.bottom + mh + 10 > window.innerHeight ? Math.max(6, r.top - mh - 4) : r.bottom + 4;
    menu.style.top = `${Math.round(topPos)}px`;
    menu.style.left = `${Math.round(Math.min(r.left, window.innerWidth - mw - 8))}px`;
    btn.setAttribute('aria-expanded', 'true');
  };

  el.btnHeaderExportMenu?.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleExportMenu(el.btnHeaderExportMenu, el.headerExportMenu);
  });
  el.btnRibbonExportMenu?.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleExportMenu(el.btnRibbonExportMenu, el.ribbonExportMenu);
  });
  el.btnAlignDropdown?.addEventListener('mousedown', (e) => {
    if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
  });
  el.btnAlignDropdown?.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleExportMenu(el.btnAlignDropdown, el.alignDropdownMenu);
  });
  el.btnTextColorDropdown?.addEventListener('mousedown', (e) => {
    if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
  });
  el.btnTextColorDropdown?.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleExportMenu(el.btnTextColorDropdown, el.textColorDropdownMenu);
  });

  el.btnHeaderFooterMenu?.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleExportMenu(el.btnHeaderFooterMenu, el.headerFooterMenu);
  });

  el.btnMoreBlocksMenu?.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleExportMenu(el.btnMoreBlocksMenu, el.moreBlocksMenu);
  });

  document.querySelectorAll('[data-block-tool]').forEach((btn) => {
    btn.addEventListener('click', () => {
      closeExportMenus();
      insertSpecialBlockTool(btn.dataset.blockTool);
    });
  });

  document.querySelectorAll('[data-hf-action]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const act = btn.dataset.hfAction;
      closeExportMenus();
      if (act === 'edit-header') {
        activateWordChromeZone('header');
      } else if (act === 'edit-footer') {
        activateWordChromeZone('footer');
      } else if (act === 'toggle-first-diff') {
        state.pageLayout.firstPageDifferent = !state.pageLayout.firstPageDifferent;
        applyWordPageLayout();
        showToast(
          state.pageLayout.firstPageDifferent
            ? 'Primera página diferente activada (Word / PDF / .docx)'
            : 'Primera página diferente desactivada',
          'info',
          2200
        );
      } else if (act === 'edit-header-first') {
        state.pageLayout.firstPageDifferent = true;
        activateWordChromeZone('header-first');
      } else if (act === 'edit-footer-first') {
        state.pageLayout.firstPageDifferent = true;
        activateWordChromeZone('footer-first');
      } else if (act === 'toggle-even-odd') {
        state.pageLayout.evenOddDifferent = !state.pageLayout.evenOddDifferent;
        applyWordPageLayout();
        showToast(
          state.pageLayout.evenOddDifferent
            ? 'Páginas pares e impares diferentes activado (.docx)'
            : 'Páginas pares e impares iguales',
          'info',
          2200
        );
      } else if (act === 'insert-page-num') {
        const cur = String(state.pageLayout.footer || '').trim();
        state.pageLayout.footer = cur ? `${cur} · Página {pág} de {total}` : 'Página {pág} de {total}';
        activateWordChromeZone('footer');
        showToast('Numeración {pág} de {total} añadida al pie de página Word', 'success', 2000);
      } else if (act === 'clear-header') {
        state.pageLayout.header = '';
        state.pageLayout.headerFirst = '';
        if (state.editingChrome === 'header' || state.editingChrome === 'header-first') state.editingChrome = null;
        syncWordPageChromeZones();
      } else if (act === 'clear-footer') {
        state.pageLayout.footer = '';
        state.pageLayout.footerFirst = '';
        if (state.editingChrome === 'footer' || state.editingChrome === 'footer-first') state.editingChrome = null;
        syncWordPageChromeZones();
      }
    });
  });

  const resolveChromeZoneFromEvent = (e) => {
    const tZone = e?.target?.closest?.('.word-chrome-zone[data-chrome]');
    if (tZone) return tZone;
    const actZone = document.activeElement?.closest?.('.word-chrome-zone[data-chrome]');
    if (actZone) return actZone;
    const sel = window.getSelection();
    const aNode = sel?.anchorNode;
    const aEl = aNode ? (aNode.nodeType === Node.TEXT_NODE ? aNode.parentElement : aNode) : null;
    return aEl?.closest?.('.word-chrome-zone[data-chrome]') || null;
  };

  const writeChromeZoneTextToState = (zone) => {
    const c = zone?.dataset?.chrome;
    const txt = zone?.textContent || '';
    if (c === 'header') state.pageLayout.header = txt;
    else if (c === 'footer') state.pageLayout.footer = txt;
    else if (c === 'header-first') state.pageLayout.headerFirst = txt;
    else if (c === 'footer-first') state.pageLayout.footerFirst = txt;
  };

  el.wordPreview?.addEventListener('input', (e) => {
    const zone = resolveChromeZoneFromEvent(e);
    if (!zone) return;
    writeChromeZoneTextToState(zone);
  });

  el.wordPreview?.addEventListener('focusout', (e) => {
    const zone = resolveChromeZoneFromEvent(e) || el.wordPreview?.querySelector(`.word-chrome-zone[data-chrome="${state.editingChrome}"]`);
    if (!zone) return;
    writeChromeZoneTextToState(zone);
    setTimeout(() => {
      if (document.activeElement?.closest?.('.word-chrome-zone')) return;
      state.editingChrome = null;
      syncWordPageChromeZones();
    }, 80);
  });

  el.wordPreview?.addEventListener('dblclick', (e) => {
    const m = getEffectivePageMetrics();
    const r = el.wordPreview.getBoundingClientRect();
    const zoomFactor = r.width / m.wPx || 1;
    const relTop = (e.clientY - r.top) / zoomFactor;
    const relBottom = (r.bottom - e.clientY) / zoomFactor;
    if (relTop >= 0 && relTop <= m.padTopPx - 6) {
      activateWordChromeZone('header');
    } else if (relBottom >= 0 && relBottom <= m.padBottomPx - 6) {
      activateWordChromeZone('footer');
    }
  });

  [
    [el.btnPageMargins, el.marginsMenu],
    [el.btnPageOrientation, el.orientationMenu],
    [el.btnPageSize, el.sizeMenu],
    [el.btnPageColumns, el.columnsMenu],
  ].forEach(([btn, menu]) => {
    btn?.addEventListener('click', (e) => {
      e.stopPropagation();
      toggleExportMenu(btn, menu, { preferUp: true });
    });
  });

  const updateTargetSectionLayout = (mutator) => {
    const hasBreaks = Boolean(el.wordPreview?.querySelector('.word-section-break'));
    if (hasBreaks) {
      const idx = state.activeSectionIdx || 0;
      const cur = state.sectionLayouts[idx] ? { ...state.sectionLayouts[idx] } : { ...state.pageLayout };
      mutator(cur);
      state.sectionLayouts[idx] = cur;
      if (idx === 0) state.pageLayout = { ...state.pageLayout, ...cur };
    } else {
      mutator(state.pageLayout);
    }
    applyWordPageLayout();
  };

  document.querySelectorAll('[data-page-margin]').forEach((btn) => {
    btn.addEventListener('click', () => {
      updateTargetSectionLayout((pl) => {
        pl.margins = btn.dataset.pageMargin || 'normal';
        pl.customMargins = null;
      });
      closeExportMenus();
      showToast(`Márgenes: ${btn.textContent.trim()}`, 'info', 2000);
    });
  });
  document.querySelectorAll('[data-page-orient]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const nextO = btn.dataset.pageOrient || 'portrait';
      updateTargetSectionLayout((pl) => { pl.orientation = nextO; });
      closeExportMenus();
      showToast(`Orientación: ${nextO === 'landscape' ? 'Horizontal' : 'Vertical'}`, 'info', 2000);
    });
  });
  document.querySelectorAll('[data-page-size]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const nextS = btn.dataset.pageSize || 'A4';
      updateTargetSectionLayout((pl) => { pl.size = nextS; });
      closeExportMenus();
      showToast(`Tamaño de hoja: ${nextS}`, 'info', 2000);
    });
  });
  document.querySelectorAll('[data-page-cols]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const nextC = Number(btn.dataset.pageCols) || 1;
      updateTargetSectionLayout((pl) => { pl.columns = nextC; });
      closeExportMenus();
      showToast(`Columnas Word (Sección ${(state.activeSectionIdx || 0) + 1}): ${nextC}`, 'info', 2000);
    });
  });

  el.previewScrollArea?.addEventListener('scroll', () => requestAnimationFrame(renderWordRulers));
  window.addEventListener('resize', () => requestAnimationFrame(renderWordRulers));
  if (typeof ResizeObserver !== 'undefined' && el.wordPreview) {
    const pageRo = new ResizeObserver(() => requestAnimationFrame(renderWordRulers));
    pageRo.observe(el.wordPreview);
    if (el.panePreview) pageRo.observe(el.panePreview);
  }

  document.addEventListener('click', (e) => {
    if (!e.target.closest('.export-dropdown-wrap')) {
      closeExportMenus();
    }
    if (ribbonCollapsed && el.ribbonShell?.classList.contains('is-flyout-open')) {
      if (!e.target.closest('#ribbonShell')) {
        el.ribbonShell.classList.remove('is-flyout-open');
      } else if (
        e.target.closest(
          '#ribbonBody button:not(#btnRibbonExportMenu):not(#btnAlignDropdown):not(#btnTextColorDropdown), #ribbonBody .sg-tile'
        )
      ) {
        el.ribbonShell.classList.remove('is-flyout-open');
      }
    }
  });

  el.btnStylesPrev?.addEventListener('click', () => {
    el.stylesGallery?.scrollBy({ left: -220, behavior: 'smooth' });
  });
  el.btnStylesNext?.addEventListener('click', () => {
    el.stylesGallery?.scrollBy({ left: 220, behavior: 'smooth' });
  });

  const exportCurrentDocx = async () => {
    closeExportMenus();
    try {
      const bytes = await buildDocxFromMarkdown(el.markdownEditor.value, {
        mediaStore: state.mediaStore,
        preservedDrawings: state.preservedDrawings,
        styles: state.stylesRegistry,
        baseFontFamily: state.docFont,
        baseFontSizePt: state.docFontSizePt,
        pageLayout: state.pageLayout,
        sectionLayouts: state.sectionLayouts,
      });
      downloadBlob(
        bytes,
        `${state.docName || 'documento'}.docx`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      showToast('Documento Word (.docx) exportado con estilos y fórmulas OMML', 'success');
    } catch (err) {
      console.error(err);
      showToast(`Error exportando .docx: ${err.message}`, 'error', 5500);
    }
  };

  const buildCleanExportContentClone = () => {
    if (!el.wordPreview) return { innerHtml: '', hasMath: false };
    const r = renderWordPreview(el.markdownEditor.value);
    patchWordPreviewBlocks(r);
    hydrateAllPendingMath(el.wordPreview);

    const clone = el.wordPreview.cloneNode(true);
    clone.querySelector('#wordHeaderZone')?.remove();
    clone.querySelector('#wordFooterZone')?.remove();
    clone.querySelector('#wordPageGuides')?.remove();

    clone.querySelectorAll(
      '.word-drag-handle, .style-tag-badge, .word-table-actions, .word-table-bar, .wt-col-bar, .wt-row-handle, .wt-col-resizer, .wt-hover-add-bubble, .wt-corner-sel, .ws-collapse-btn, .word-img-grip, .word-section-banner, .word-comment-chip'
    ).forEach((node) => node.remove());

    clone.querySelectorAll('.word-section-hidden').forEach((node) => node.classList.remove('word-section-hidden'));
    clone.querySelectorAll('.wt-cell-selected, .active').forEach((node) => node.classList.remove('wt-cell-selected', 'active'));

    clone.querySelectorAll('table.word-table').forEach((tbl) => {
      const firstCol = tbl.querySelector('colgroup > col:first-child');
      if (firstCol && (firstCol.style.width === '24px' || !firstCol.getAttribute('data-col'))) {
        firstCol.remove();
      }
    });

    clone.querySelectorAll('img').forEach((img) => {
      const key = img.getAttribute('data-media-key') || img.getAttribute('src') || '';
      const asset = state.mediaStore[key];
      if (asset?.dataUrl && !String(img.getAttribute('src') || '').startsWith('data:')) {
        img.setAttribute('src', asset.dataUrl);
      }
    });

    clone.querySelectorAll('*').forEach((node) => {
      node.removeAttribute('contenteditable');
      node.removeAttribute('draggable');
      Array.from(node.attributes).forEach((attr) => {
        if (attr.name.startsWith('data-') && attr.name !== 'data-section-cols') node.removeAttribute(attr.name);
      });
    });

    const hasMath = Boolean(clone.querySelector('.katex, .word-math-block, .word-math-inline'));
    return { innerHtml: clone.innerHTML, hasMath };
  };

  const buildWordDocumentCssText = () => {
    const m = getEffectivePageMetrics();
    const fontFamily = state.docFont || 'Calibri, Segoe UI, Arial, sans-serif';
    const fontSizePt = Number(state.docFontSizePt || 11);
    const customCss = (el.customWordStylesCss?.textContent || '').replace(/<\/style>/gi, '<\\/style>');
    return `
    *, *::before, *::after { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    body {
      margin: 0;
      padding: 32px 16px;
      background: #f1f5f9;
      color: #0f172a;
      font-family: ${fontFamily};
      font-size: ${fontSizePt}pt;
      line-height: 1.55;
      -webkit-font-smoothing: antialiased;
    }
    .doc-sheet {
      position: relative;
      max-width: ${m.wPx}px;
      min-height: ${m.hPx}px;
      margin: 0 auto;
      padding: ${m.padTopPx}px ${m.padRightPx}px ${m.padBottomPx}px ${m.padLeftPx}px;
      background: #ffffff;
      box-shadow: 0 8px 32px rgba(15, 23, 42, 0.08);
      border-radius: 4px;
    }
    .doc-body.word-cols-2, .word-section-cols[data-section-cols="2"] { column-count: 2; column-gap: 28px; column-rule: 1px solid rgba(148, 163, 184, 0.28); }
    .doc-body.word-cols-3, .word-section-cols[data-section-cols="3"] { column-count: 3; column-gap: 22px; column-rule: 1px solid rgba(148, 163, 184, 0.28); }
    .doc-body.word-cols-2 .ws-Titulo,
    .doc-body.word-cols-3 .ws-Titulo,
    .word-toc-box,
    .word-footnotes-box,
    .word-page-break { column-span: all; }
    .word-table-wrap, .word-table tr, .word-math-block, .ws-Imagen, .word-code-block { break-inside: avoid; page-break-inside: avoid; }
    .ws-Titulo1, .ws-Titulo2, .ws-Titulo3, .ws-Titulo4, .ws-Titulo1-Num, .ws-Titulo2-Num, .ws-Titulo3-Num, .ws-Titulo4-Num { break-after: avoid; page-break-after: avoid; }
    .word-page-break { height: 0; margin: 16px 0; border-top: 1px dashed #cbd5e1; font-size: 0; color: transparent; break-before: page; page-break-before: always; }
    .doc-header, .doc-footer { font-size: 10pt; color: #64748b; text-align: center; padding: 4px 0; }
    .doc-header { border-bottom: 1px solid #e2e8f0; margin-bottom: 14px; }
    .doc-footer { border-top: 1px solid #e2e8f0; margin-top: 18px; }
    .word-block { margin: 0 0 10px; }
    .word-empty-para { min-height: 1.2em; }
    .ws-Titulo { font-size: 26px; font-weight: 700; color: #0f172a; text-align: center; margin: 4px 0 18px; padding-bottom: 8px; border-bottom: 2px solid #cbd5e1; }
    .ws-Titulo1, .ws-Titulo1-Num { font-size: 20px; font-weight: 700; color: #1e3a8a; margin: 22px 0 8px; }
    .ws-Titulo2, .ws-Titulo2-Num { font-size: 16.5px; font-weight: 700; color: #1d4ed8; margin: 16px 0 6px; }
    .ws-Titulo3, .ws-Titulo3-Num { font-size: 15px; font-weight: 700; color: #334155; margin: 12px 0 5px; }
    .ws-Titulo4, .ws-Titulo4-Num { font-size: 14.5px; font-weight: 700; color: #475569; margin: 10px 0 4px; }
    .ws-heading-num { display: inline-block; margin-right: 7px; }
    .ws-Normal { color: #111827; }
    .ws-Normal-Rev, .ws-Parrafo-lista-Rev, .ws-Parrafo-numerado-Rev { color: #dc2626 !important; }
    .ws-Normal-OK, .ws-Parrafo-lista-OK, .ws-Parrafo-numerado-OK { color: #15803d !important; }
    .ws-list-bullet, .ws-list-num { display: flex; align-items: baseline; gap: 8px; margin-bottom: 6px; }
    .ws-list-marker { font-weight: 700; min-width: 18px; flex-shrink: 0; }
    .ws-task-row { display: flex; align-items: baseline; gap: 8px; }
    .ws-task-done { text-decoration: line-through; opacity: 0.72; }
    .ws-Quote { border-left: 3px solid #94a3b8; padding: 4px 12px; margin: 8px 0; color: #475569; font-style: italic; background: rgba(148, 163, 184, 0.08); border-radius: 0 4px 4px 0; }
    .ws-Hr { border: none; border-top: 1.5px solid #cbd5e1; margin: 14px 0; }
    .ws-Imagen { text-align: center; margin: 14px 0 6px; }
    .word-img-box { display: inline-block; max-width: 100%; vertical-align: middle; }
    .word-img-box img, .word-img-box svg, .ws-Imagen img, .ws-Imagen svg { max-width: 100%; height: auto; border-radius: 4px; display: block; margin: 0 auto; }
    .ws-Pie-de-Imagen, .ws-Pie-de-Tabla { text-align: center; font-size: 13px; font-style: italic; color: #475569; margin: 4px 0 16px; }
    .word-math-block { margin: 12px 0; text-align: center; overflow-x: auto; }
    .word-toc-box { background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 12px 16px; margin: 12px 0 18px; }
    .word-toc-title { font-size: 14px; font-weight: 700; color: #1e3a8a; margin-bottom: 8px; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px; }
    .word-toc-item { display: flex; justify-content: space-between; gap: 8px; color: #1e293b; text-decoration: none; font-size: 13px; border-bottom: 1px dotted #cbd5e1; padding: 2px 0; }
    .word-fn-ref { font-size: 0.75em; vertical-align: super; color: #185abd; font-weight: 700; text-decoration: none; }
    .word-footnotes-box { margin-top: 24px; padding-top: 10px; border-top: 1.5px solid #94a3b8; font-size: 12px; color: #334155; }
    .word-footnotes-title { font-size: 11px; font-weight: 700; color: #64748b; text-transform: uppercase; margin-bottom: 4px; }
    .word-code-block { background: #f8fafc; border: 1px solid #cbd5e1; border-left: 3.5px solid #185abd; border-radius: 4px; padding: 10px 12px; margin: 10px 0 14px; font-family: ui-monospace, Consolas, monospace; font-size: 12px; white-space: pre-wrap; }
    .word-code-lang { display: inline-block; font-size: 10px; font-weight: 700; text-transform: uppercase; color: #475569; background: #e2e8f0; padding: 1px 6px; border-radius: 3px; margin-bottom: 6px; }
    .word-table-wrap { margin: 12px 0; overflow-x: auto; }
    .word-table { width: 100%; border-collapse: collapse; margin: 0; font-size: 14px; }
    .word-table.wt-fit-window { width: 100%; table-layout: auto; }
    .word-table.wt-fit-content { width: auto; max-width: 100%; table-layout: auto; }
    .word-table.wt-fit-fixed { width: auto; table-layout: fixed; }
    .word-table th, .word-table td { border: 1px solid #cbd5e1; padding: 7px 10px; text-align: left; vertical-align: top; overflow-wrap: anywhere; }
    .word-table th { background: #e2e8f0; font-weight: 700; }
    sub, sup { font-size: 0.75em; line-height: 0; }
    code { font-family: ui-monospace, SFMono-Regular, Consolas, monospace; background: #f1f5f9; padding: 1px 4px; border-radius: 3px; font-size: 0.9em; }
    @media (max-width: 780px) {
      body { padding: 12px 6px; }
      .doc-sheet { padding: 28px 20px; }
      .doc-body.word-cols-2, .doc-body.word-cols-3 { column-count: 1; }
    }
    @media print {
      body { background: #ffffff; padding: 0; }
      .doc-sheet { max-width: none; width: 100%; min-height: auto; padding: 0; box-shadow: none; border-radius: 0; }
      .word-page-break { border: none; margin: 0; }
    }
${customCss}`;
  };

  const buildStandaloneHtmlExport = () => {
    const { innerHtml, hasMath } = buildCleanExportContentClone();
    const m = getEffectivePageMetrics();
    const docTitle = state.docName || 'documento';
    const hdrRaw = String(state.pageLayout?.header || '').trim();
    const ftrRaw = String(state.pageLayout?.footer || '').trim();
    const resolveFieldTokens = (txt) => txt.replace(/\{p[aá]g\}/gi, '1').replace(/\{total\}/gi, '1');
    const headerHtml = hdrRaw ? `<header class="doc-header">${escapeHtml(resolveFieldTokens(hdrRaw))}</header>` : '';
    const footerHtml = ftrRaw ? `<footer class="doc-footer">${escapeHtml(resolveFieldTokens(ftrRaw))}</footer>` : '';
    const katexStyleBlock = hasMath && _cachedVendorKatexCss
      ? `\n  <style data-katex-offline="1">\n${_cachedVendorKatexCss}\n  </style>`
      : '';
    const colsClass = m.cols === 2 ? ' word-cols-2' : m.cols === 3 ? ' word-cols-3' : '';

    return `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${escapeHtml(docTitle)}</title>${katexStyleBlock}
  <style>
${buildWordDocumentCssText()}
  </style>
</head>
<body>
  <article class="doc-sheet">
    ${headerHtml}
    <div class="doc-body${colsClass}">
      ${innerHtml}
    </div>
    ${footerHtml}
  </article>
</body>
</html>`;
  };

  const exportWordFaithfulPdf = () => {
    closeExportMenus();
    syncDynamicPrintPageCss();
    const { innerHtml, hasMath } = buildCleanExportContentClone();
    const m = getEffectivePageMetrics();
    const colsClass = m.cols === 2 ? ' word-cols-2' : m.cols === 3 ? ' word-cols-3' : '';
    const pageCss = el.dynamicPrintPageCss?.textContent || '';
    const hdrRaw = String(state.pageLayout?.header || '').trim();
    const ftrRaw = String(state.pageLayout?.footer || '').trim();
    const cleanChrome = (txt) => txt.replace(/\{p[aá]g\}/gi, '').replace(/\{total\}/gi, '').replace(/\s*·\s*$/g, '').trim();
    const hdrClean = cleanChrome(hdrRaw);
    const ftrClean = cleanChrome(ftrRaw);

    const katexCssTag = hasMath ? `\n  <link rel="stylesheet" href="${new URL('./vendor/katex.min.css', window.location.href).href}" />` : '';
    const printDocHtml = `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <title>${escapeHtml(state.docName || 'documento')}</title>${katexCssTag}
  <style>
${pageCss}
${buildWordDocumentCssText()}
    .print-layout-table { width: 100%; border-collapse: collapse; border: none; }
    .print-layout-table > thead { display: table-header-group; }
    .print-layout-table > tfoot { display: table-footer-group; }
    .print-layout-table td, .print-layout-table th { border: none; padding: 0; vertical-align: top; }
    .print-running-hdr { font-size: 9.5pt; color: #64748b; text-align: center; padding-bottom: 8px; border-bottom: 1px solid #e2e8f0; margin-bottom: 12px; }
    .print-running-ftr { font-size: 9.5pt; color: #64748b; text-align: center; padding-top: 8px; border-top: 1px solid #e2e8f0; margin-top: 12px; }
  </style>
</head>
<body>
  <article class="doc-sheet">
    <table class="print-layout-table">
      ${hdrClean ? `<thead><tr><td><div class="print-running-hdr">${escapeHtml(hdrClean)}</div></td></tr></thead>` : ''}
      <tbody><tr><td><div class="doc-body${colsClass}">${innerHtml}</div></td></tr></tbody>
      ${ftrClean ? `<tfoot><tr><td><div class="print-running-ftr">${escapeHtml(ftrClean)}</div></td></tr></tfoot>` : ''}
    </table>
  </article>
</body>
</html>`;

    document.getElementById('docxmdPrintFrame')?.remove();
    const iframe = document.createElement('iframe');
    iframe.id = 'docxmdPrintFrame';
    iframe.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;opacity:0;pointer-events:none;';
    document.body.appendChild(iframe);
    const iDoc = iframe.contentDocument || iframe.contentWindow?.document;
    if (!iDoc) {
      window.print();
      return;
    }
    iDoc.open();
    iDoc.write(printDocHtml);
    iDoc.close();
    setTimeout(() => {
      try {
        iframe.contentWindow?.focus();
        iframe.contentWindow?.print();
      } catch {
        window.print();
      }
    }, 280);
  };

  const exportCurrentHtml = async () => {
    closeExportMenus();
    await warmVendorKatexCss();
    const html = buildStandaloneHtmlExport();
    if (!html) return;
    const filename = `${state.docName || 'documento'}.html`;
    downloadBlob(html, filename, 'text/html;charset=utf-8');
    showToast(`Documento HTML 100% offline (${filename}) exportado`, 'success');
  };

  const exportMdStandalone = () => {
    closeExportMenus();
    const standalone = buildStandaloneMarkdownWithEmbeddedMedia(el.markdownEditor.value);
    downloadBlob(standalone, `${state.docName || 'documento'}.md`, 'text/markdown;charset=utf-8');
    showToast('Markdown (.md) con imágenes embebidas descargado', 'success');
  };

  const exportMdCanonical = () => {
    closeExportMenus();
    const canonical = buildCanonicalMarkdownExport(el.markdownEditor.value);
    const filename = `${state.docName || 'documento'}_canonico.md`;
    downloadBlob(canonical, filename, 'text/markdown;charset=utf-8');
    showToast(`Markdown canónico (${filename}) descargado`, 'success');
  };

  const copyMdCanonical = async () => {
    closeExportMenus();
    const canonical = buildCanonicalMarkdownExport(el.markdownEditor.value);
    state.lastCanonicalClipboard = canonical;
    let copied = false;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(canonical);
        copied = true;
      }
    } catch {}
    if (!copied) {
      const tmp = document.createElement('textarea');
      tmp.value = canonical;
      tmp.style.cssText = 'position:fixed;left:-9999px;top:-9999px;';
      document.body.appendChild(tmp);
      tmp.select();
      try { copied = document.execCommand('copy'); } catch {}
      tmp.remove();
    }
    showToast('Markdown canónico copiado al portapapeles', 'success');
  };

  const exportZipPackage = async () => {
    closeExportMenus();
    try {
      const JSZip = window.JSZip;
      const zip = new JSZip();
      zip.file(`${state.docName || 'documento'}.md`, upsertHiddenStylesBlock(el.markdownEditor.value));
      for (const [key, asset] of Object.entries(state.mediaStore)) {
        zip.file(key, asset.bytes);
      }
      const blob = await zip.generateAsync({ type: 'blob' });
      downloadBlob(blob, `${state.docName || 'documento'}.zip`, 'application/zip');
      showToast('Paquete .zip (.md + media/) descargado', 'success');
    } catch (err) {
      showToast(`Error generando .zip: ${err.message}`, 'error');
    }
  };

  el.btnExportDocx?.addEventListener('click', exportCurrentDocx);
  el.btnExportHtml?.addEventListener('click', exportCurrentHtml);
  el.btnExportMdStandalone?.addEventListener('click', exportMdStandalone);
  el.btnExportMdCanonical?.addEventListener('click', exportMdCanonical);
  el.btnCopyMdCanonical?.addEventListener('click', copyMdCanonical);
  el.btnExportZip?.addEventListener('click', exportZipPackage);
  el.btnPrint?.addEventListener('click', exportWordFaithfulPdf);

  document.querySelectorAll('[data-export-action]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const act = btn.dataset.exportAction;
      if (act === 'docx') exportCurrentDocx();
      else if (act === 'html') exportCurrentHtml();
      else if (act === 'md') exportMdStandalone();
      else if (act === 'md-canonical') exportMdCanonical();
      else if (act === 'md-canonical-copy') copyMdCanonical();
      else if (act === 'zip') exportZipPackage();
      else if (act === 'print') exportWordFaithfulPdf();
    });
  });

  // Wrap selection with **, *, u, ~~, ` (works on multi-cell table selection, multi-paragraph Word selection, and Markdown)
  document.querySelectorAll('[data-wrap]').forEach((btn) => {
    btn.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
    });
    btn.addEventListener('click', () => applyWrapToken(btn.dataset.wrap));
  });

  const updateTextColorPreview = (colorVal) => {
    if (!el.textColorBarPreview) return;
    el.textColorBarPreview.classList.remove('r-a-red', 'r-a-green', 'r-a-auto');
    el.textColorBarPreview.style.color = '';
    el.textColorBarPreview.style.borderBottomColor = '';
    if (colorVal === '#dc2626') el.textColorBarPreview.classList.add('r-a-red');
    else if (colorVal === '#15803d') el.textColorBarPreview.classList.add('r-a-green');
    else if (colorVal === 'clear') el.textColorBarPreview.classList.add('r-a-auto');
    else {
      el.textColorBarPreview.style.color = colorVal;
      el.textColorBarPreview.style.borderBottom = `3px solid ${colorVal}`;
    }
  };

  // Text color buttons (dropdown presets + custom color picker)
  document.querySelectorAll('[data-textcolor]').forEach((btn) => {
    btn.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
    });
    btn.addEventListener('click', () => {
      const c = btn.dataset.textcolor;
      updateTextColorPreview(c);
      closeExportMenus();
      applyTextColorToSelection(c);
    });
  });

  el.customTextColorInput?.closest('.r-menu-color-item')?.addEventListener('click', (e) => {
    e.stopPropagation();
  });
  el.customTextColorInput?.addEventListener('input', () => {
    updateTextColorPreview(el.customTextColorInput.value);
  });
  el.customTextColorInput?.addEventListener('change', () => {
    const c = el.customTextColorInput.value;
    updateTextColorPreview(c);
    closeExportMenus();
    applyTextColorToSelection(c);
  });

  // Font family & font size Ribbon controls (applies to selected text/cells or document base typography)
  document.addEventListener('selectionchange', () => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !el.wordPreview) return;
    const range = sel.getRangeAt(0);
    if (el.wordPreview.contains(range.commonAncestorContainer)) {
      state.lastEditorSide = 'word';
      state.savedWordRange = range.cloneRange();
      const startEl = range.startContainer.nodeType === Node.TEXT_NODE ? range.startContainer.parentElement : range.startContainer;
      const editable = startEl?.closest?.('.word-editable-text');
      if (editable) {
        if (state.tableSelection && !editable.closest('.word-table-wrap')) {
          clearTableCellSelection();
        }
        state.activeWordLineRange = {
          lineStart: Number(editable.dataset.lineStart),
          lineEnd: Number(editable.dataset.lineEnd ?? editable.dataset.lineStart),
          kind: editable.dataset.blockKind || 'paragraph',
        };
      }
      syncFontRibbonFromCursor();
      if (
        !state.isSyncingEq &&
        el.eqEditorPanel &&
        !el.eqEditorPanel.classList.contains('hidden') &&
        !startEl?.closest?.('.word-eq-editable') &&
        !document.activeElement?.closest?.('#eqEditorPanel, #eqStructPopover, math-field')
      ) {
        setEqEditorOpen(false);
      }
    }
  });

  const captureMdSelection = () => {
    state.lastEditorSide = 'markdown';
    state.savedMdSelection = {
      start: el.markdownEditor?.selectionStart ?? 0,
      end: el.markdownEditor?.selectionEnd ?? 0,
    };
  };
  ['focus', 'click', 'mouseup', 'keyup', 'select', 'input'].forEach((evt) =>
    el.markdownEditor?.addEventListener(evt, captureMdSelection)
  );

  el.fontFamilySelect?.addEventListener('change', () => {
    applyTypographySelectionOrDoc({ fontFamily: el.fontFamilySelect.value });
  });
  el.fontSizeSelect?.addEventListener('change', () => {
    const pt = parseFloat(el.fontSizeSelect.value);
    if (Number.isFinite(pt)) applyTypographySelectionOrDoc({ fontSizePt: pt });
  });

  const stepFontSize = (dir) => {
    const steps = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];
    const cur = parseFloat(el.fontSizeSelect?.value) || state.docFontSizePt || 11;
    let next = cur;
    if (dir > 0) {
      next = steps.find((s) => s > cur) || Math.min(72, cur + 2);
    } else {
      next = [...steps].reverse().find((s) => s < cur) || Math.max(8, cur - 2);
    }
    setSelectValueWithFallback(el.fontSizeSelect, next);
    applyTypographySelectionOrDoc({ fontSizePt: next });
  };

  [el.btnFontGrow, el.btnFontShrink].forEach((b) => {
    b?.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
    });
  });
  el.btnFontGrow?.addEventListener('click', () => stepFontSize(1));
  el.btnFontShrink?.addEventListener('click', () => stepFontSize(-1));

  // Portapapeles Ribbon buttons
  [
    el.btnClipboardCut,
    el.btnClipboardCopy,
    el.btnClipboardPaste,
    el.btnFormatPainter,
    el.btnClearFormatting,
    el.btnParaChecklist,
    el.btnParaOutdent,
    el.btnParaIndent,
  ].forEach((b) => {
    b?.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview') || (b === el.btnFormatPainter && document.activeElement === el.markdownEditor)) {
        e.preventDefault();
      }
    });
  });
  el.btnClipboardCopy?.addEventListener('click', () => handleClipboardCopy({ cut: false }));
  el.btnClipboardCut?.addEventListener('click', () => handleClipboardCopy({ cut: true }));
  el.btnClipboardPaste?.addEventListener('click', () => handleClipboardPaste());

  el.btnFormatPainter?.addEventListener('click', (e) => {
    if (e.detail >= 2) {
      captureFormatFromSelection({ forceCapture: true, sticky: true });
      return;
    }
    captureFormatFromSelection({ sticky: false });
  });
  el.btnFormatPainter?.addEventListener('dblclick', (e) => {
    e.preventDefault();
    captureFormatFromSelection({ forceCapture: true, sticky: true });
  });

  el.btnClearFormatting?.addEventListener('click', (e) => {
    if (e.detail >= 2) return;
    if (state.clearFormattingSticky) {
      clearFormattingStickyMode();
      return;
    }
    deactivateStickyFormatModes({ except: 'clear' });
    clearFormattingSelection();
  });
  el.btnClearFormatting?.addEventListener('dblclick', (e) => {
    e.preventDefault();
    deactivateStickyFormatModes({ except: 'clear' });
    state.clearFormattingSticky = true;
    el.btnClearFormatting?.classList.add('active', 'sticky');
    document.body.classList.add('clear-format-active');
    clearFormattingSelection({ silent: true });
    showToast('Modo Borrar formato continuo activado (Esc u otro botón para salir)', 'info', 2600);
  });

  el.wordPreview?.addEventListener('mouseup', () => {
    if (state.copiedFormat) {
      setTimeout(() => applyCopiedFormatToSelection('word'), 0);
    } else if (state.clearFormattingSticky) {
      setTimeout(() => clearFormattingSelection({ silent: true, targetOrigin: 'word' }), 0);
    }
  });
  el.markdownEditor?.addEventListener('mouseup', () => {
    if (state.copiedFormat) {
      setTimeout(() => applyCopiedFormatToSelection('markdown'), 0);
    } else if (state.clearFormattingSticky) {
      setTimeout(() => clearFormattingSelection({ silent: true, targetOrigin: 'markdown' }), 0);
    }
  });
  el.ribbonBody?.addEventListener('click', (e) => {
    const btn = e.target.closest?.('button, .sg-tile, label.file-btn');
    if (!btn) return;
    if (btn === el.btnFormatPainter || btn === el.btnClearFormatting) return;
    if (state.formatPainterSticky || state.clearFormattingSticky || state.copiedFormat) {
      deactivateStickyFormatModes();
    }
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && (state.copiedFormat || state.clearFormattingSticky || state.formatPainterSticky)) {
      deactivateStickyFormatModes();
    }
  });

  // Párrafo Ribbon tools (checklist, indent, outdent, alignment)
  el.btnParaChecklist?.addEventListener('click', toggleChecklistOnSelection);
  el.btnParaOutdent?.addEventListener('click', () => adjustIndentSelection(-1));
  el.btnParaIndent?.addEventListener('click', () => adjustIndentSelection(1));
  el.alignBtns?.forEach((btn) => {
    btn.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
    });
    btn.addEventListener('click', () => {
      const alignVal = btn.dataset.align || 'left';
      const svgNode = btn.querySelector('svg');
      if (svgNode && el.alignDropdownIcon) {
        el.alignDropdownIcon.innerHTML = svgNode.outerHTML;
      }
      closeExportMenus();
      applyParagraphAlignment(alignVal);
    });
  });

  // Task checkbox click toggle in Word Preview
  el.wordPreview?.addEventListener('change', (e) => {
    const cb = e.target.closest('.word-task-checkbox');
    if (!cb) return;
    const lineNum = Number(cb.dataset.taskLine);
    const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
    const ln = lines[lineNum];
    if (!ln) return;
    lines[lineNum] = ln.replace(/^(\s*[-*+]\s+\[)[ xX](\])/, `$1${cb.checked ? 'x' : ' '}$2`);
    el.markdownEditor.value = lines.join('\n');
    updateEditorAndPreview({ immediateHistory: true });
  });

  // Style buttons & quick snippets
  document.querySelectorAll('[data-style]').forEach((btn) => {
    btn.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
    });
    btn.addEventListener('click', () => applyWordStyleToSelection(btn.dataset.style));
  });

  document.querySelectorAll('[data-insert]').forEach((btn) => {
    btn.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview') && btn.dataset.markdownOnly !== '1') {
        e.preventDefault();
      }
    });
    btn.addEventListener('click', () => {
      const snippet = btn.dataset.insert.replace(/\\n/g, '\n');
      if (btn.dataset.markdownOnly === '1') {
        insertAtCursor(el.markdownEditor, snippet);
        state.lastEditorSide = 'markdown';
        updateEditorAndPreview();
        return;
      }
      insertMarkdownSnippetAtActiveCursor(snippet);
    });
  });

  el.btnInsertTable.addEventListener('click', () => {
    const tpl = `| Parámetro | Expresión | Valor |\n| --- | --- | --- |\n| Energía | $E = mc^2$ | $9 \\times 10^{16}\\text{ J}$ |\n\nTabla 1: Descripción de la tabla. {.Pie-de-Tabla}`;
    insertMarkdownSnippetAtActiveCursor(tpl, { mode: 'block' });
  });

  el.btnInsertChart?.addEventListener('click', openChartModal);
  el.btnCloseChartModal?.addEventListener('click', closeChartModal);
  el.btnCancelChartModal?.addEventListener('click', closeChartModal);
  el.chartModal?.addEventListener('click', (e) => {
    if (e.target === el.chartModal) closeChartModal();
  });
  el.chartTypeBtns?.forEach((btn) => {
    btn.addEventListener('click', () => {
      const prevSample = CHART_SAMPLES[state.chartType];
      state.chartType = btn.dataset.chartType || 'column';
      el.chartTypeBtns.forEach((b) => b.classList.toggle('active', b === btn));
      if (el.chartDataHint) el.chartDataHint.textContent = CHART_HINTS[state.chartType] || '';
      if (el.chartDataInput && (!el.chartDataInput.value.trim() || el.chartDataInput.value.trim() === prevSample)) {
        el.chartDataInput.value = CHART_SAMPLES[state.chartType] || CHART_SAMPLES.column;
      }
      renderChartLivePreview();
    });
  });
  [el.chartTitleInput, el.chartPaletteSelect, el.chartDataInput].forEach((node) => {
    node?.addEventListener('input', renderChartLivePreview);
    node?.addEventListener('change', renderChartLivePreview);
  });
  el.btnChartLoadSample?.addEventListener('click', () => {
    if (el.chartDataInput) el.chartDataInput.value = CHART_SAMPLES[state.chartType] || CHART_SAMPLES.column;
    renderChartLivePreview();
  });
  el.btnChartImportDocTable?.addEventListener('click', () => {
    const tables = extractTablesFromMarkdown(el.markdownEditor?.value || '');
    const idx = parseInt(el.chartDocTableSelect?.value || '0', 10);
    if (tables[idx] && el.chartDataInput) {
      el.chartDataInput.value = tables[idx].csv;
      renderChartLivePreview();
      showToast('Datos importados desde la tabla del documento', 'success', 2000);
    } else {
      showToast('No hay tablas disponibles en el documento', 'info', 2000);
    }
  });
  el.chartCsvFileInput?.addEventListener('change', async () => {
    const file = el.chartCsvFileInput.files?.[0];
    if (!file) return;
    const txt = await file.text();
    if (el.chartDataInput) el.chartDataInput.value = txt.trim();
    if (el.chartTitleInput && (!el.chartTitleInput.value || el.chartTitleInput.value === 'Comparativa de Resultados')) {
      el.chartTitleInput.value = file.name.replace(/\.[^.]+$/, '');
    }
    el.chartCsvFileInput.value = '';
    renderChartLivePreview();
  });
  el.btnInsertChartConfirm?.addEventListener('click', () => {
    const title = el.chartTitleInput?.value?.trim() || 'Gráfica de datos';
    const svg = buildChartSvgMarkup({
      type: state.chartType || 'column',
      title,
      dataText: el.chartDataInput?.value || '',
      paletteKey: el.chartPaletteSelect?.value || 'office',
    });
    closeChartModal();
    insertMarkdownSnippetAtActiveCursor(`${svg}\n\nFigura: ${title}. {.Pie-de-Imagen}`, { mode: 'block' });
    showToast('Gráfica vectorial insertada en el documento', 'success', 2200);
  });

  // Interactive SVG Drawing Studio Modal
  const setSvgTool = (toolName) => {
    state.svgStudio.tool = toolName;
    el.svgToolBtns?.forEach((b) => b.classList.toggle('active', b.dataset.svgTool === toolName));
    renderSvgStudioCanvas();
  };

  let lastWrapW = 0;
  let lastWrapH = 0;
  const syncCanvasToWrap = (force = false) => {
    if (!el.shapeLivePreview || !el.shapeAutoFit?.checked || el.shapeModal?.classList.contains('hidden')) return;
    const rect = el.shapeLivePreview.getBoundingClientRect();
    if (rect.width < 80 || rect.height < 80) return;
    const nw = Math.max(200, Math.min(1400, Math.floor(rect.width - 24)));
    const nh = Math.max(140, Math.min(900, Math.floor(rect.height - 24)));
    if (!force && Math.abs(nw - lastWrapW) < 2 && Math.abs(nh - lastWrapH) < 2) return;
    lastWrapW = nw;
    lastWrapH = nh;
    if (state.svgStudio.preserveLoadedOnce) {
      state.svgStudio.preserveLoadedOnce = false;
      return;
    }
    if (el.shapeWidth) el.shapeWidth.value = String(nw);
    if (el.shapeHeight) el.shapeHeight.value = String(nh);
    renderSvgStudioCanvas();
  };

  if (typeof ResizeObserver !== 'undefined' && el.shapeLivePreview) {
    const ro = new ResizeObserver(() => requestAnimationFrame(() => syncCanvasToWrap()));
    ro.observe(el.shapeLivePreview);
  }
  el.shapeAutoFit?.addEventListener('change', () => {
    if (el.shapeAutoFit.checked) syncCanvasToWrap(true);
  });

  el.btnOpenShapeModal?.addEventListener('click', () => {
    if (el.btnInsertShapeConfirm) el.btnInsertShapeConfirm.textContent = 'Insertar en Documento';
    state.svgStudio.preserveLoadedOnce = false;
    loadSvgMarkupIntoStudio(null, null);
    el.shapeModal?.classList.remove('hidden');
    requestAnimationFrame(() => syncCanvasToWrap(true));
  });

  el.svgToolBtns?.forEach((btn) => {
    btn.addEventListener('click', () => setSvgTool(btn.dataset.svgTool || 'rect'));
  });

  el.btnSvgBringFront?.addEventListener('click', () => reorderSvgSelection('front'));
  el.btnSvgStepForward?.addEventListener('click', () => reorderSvgSelection('forward'));
  el.btnSvgStepBackward?.addEventListener('click', () => reorderSvgSelection('backward'));
  el.btnSvgSendBack?.addEventListener('click', () => reorderSvgSelection('back'));
  el.btnSvgAlignLeft?.addEventListener('click', () => alignSvgSelection('left'));
  el.btnSvgAlignCenter?.addEventListener('click', () => alignSvgSelection('center'));
  el.btnSvgDuplicate?.addEventListener('click', () => duplicateSvgSelection());

  el.btnSvgPresetFlow?.addEventListener('click', () => {
    if (el.shapeWidth) el.shapeWidth.value = '560';
    if (el.shapeHeight) el.shapeHeight.value = '180';
    state.svgStudio.nextId = 1;
    state.svgStudio.selectedIds = [];
    state.svgStudio.items = [
      {
        id: 's1',
        type: 'roundRect',
        radius: 10,
        x1: 30,
        y1: 48,
        x2: 190,
        y2: 128,
        fill: '#dbeafe',
        noFill: false,
        stroke: '#1d4ed8',
        noStroke: false,
        strokeWidth: 2,
        strokeDash: 'solid',
        textColor: '#0f172a',
        fontSize: 13,
        label: 'Entrada',
      },
      {
        id: 's2',
        type: 'roundRect',
        radius: 10,
        x1: 320,
        y1: 48,
        x2: 520,
        y2: 128,
        fill: '#dcfce7',
        noFill: false,
        stroke: '#15803d',
        noStroke: false,
        strokeWidth: 2,
        strokeDash: 'solid',
        textColor: '#0f172a',
        fontSize: 13,
        label: 'Salida Word',
      },
      {
        id: 's3',
        type: 'arrow',
        x1: 190,
        y1: 88,
        x2: 320,
        y2: 88,
        fromId: 's1',
        fromPort: 'e',
        toId: 's2',
        toPort: 'w',
        fill: '#dbeafe',
        noFill: true,
        stroke: '#1e293b',
        noStroke: false,
        strokeWidth: 2.5,
        strokeDash: 'solid',
      },
    ];
    state.svgStudio.nextId = 4;
    recordSvgHistory();
    renderSvgStudioCanvas();
  });

  const deleteSelectedSvgItems = () => {
    const selSet = new Set(state.svgStudio.selectedIds || []);
    if (!selSet.size) return;
    state.svgStudio.items = state.svgStudio.items.filter((it) => !selSet.has(it.id));
    state.svgStudio.selectedIds = [];
    recordSvgHistory();
    renderSvgStudioCanvas();
  };

  el.btnSvgUndo?.addEventListener('click', () => restoreSvgHistoryAt(state.svgStudio.historyIdx - 1));
  el.btnSvgRedo?.addEventListener('click', () => restoreSvgHistoryAt(state.svgStudio.historyIdx + 1));
  el.btnSvgDeleteSel?.addEventListener('click', deleteSelectedSvgItems);

  el.btnSvgClear?.addEventListener('click', () => {
    if (!state.svgStudio.items.length) return;
    state.svgStudio.items = [];
    state.svgStudio.selectedIds = [];
    recordSvgHistory();
    renderSvgStudioCanvas();
  });

  [el.shapeWidth, el.shapeHeight].forEach((c) => c?.addEventListener('input', () => renderSvgStudioCanvas()));

  const applyToSelectedSvgItems = (mutator, recordHist = false) => {
    const selIds = state.svgStudio.selectedIds || [];
    if (!selIds.length) return;
    const selSet = new Set(selIds);
    for (const it of state.svgStudio.items) {
      if (selSet.has(it.id)) mutator(it);
    }
    if (recordHist) recordSvgHistory();
    renderSvgStudioCanvas();
  };

  el.shapeFill?.addEventListener('input', () => applyToSelectedSvgItems((it) => (it.fill = el.shapeFill.value)));
  el.shapeFill?.addEventListener('change', () => recordSvgHistory());
  el.shapeNoFill?.addEventListener('change', () => applyToSelectedSvgItems((it) => (it.noFill = el.shapeNoFill.checked), true));
  el.shapeStroke?.addEventListener('input', () => applyToSelectedSvgItems((it) => (it.stroke = el.shapeStroke.value)));
  el.shapeStroke?.addEventListener('change', () => recordSvgHistory());
  el.shapeNoStroke?.addEventListener('change', () => applyToSelectedSvgItems((it) => (it.noStroke = el.shapeNoStroke.checked), true));
  el.shapeStrokeWidth?.addEventListener('input', () =>
    applyToSelectedSvgItems((it) => (it.strokeWidth = Math.max(1, parseFloat(el.shapeStrokeWidth.value) || 2)))
  );
  el.shapeStrokeWidth?.addEventListener('change', () => recordSvgHistory());
  el.shapeStrokeDash?.addEventListener('change', () =>
    applyToSelectedSvgItems((it) => (it.strokeDash = el.shapeStrokeDash.value || 'solid'), true)
  );
  el.shapeRadius?.addEventListener('input', () => {
    const r = Math.max(0, Math.min(40, parseInt(el.shapeRadius.value, 10) || 0));
    if (el.shapeRadiusVal) el.shapeRadiusVal.textContent = String(r);
    applyToSelectedSvgItems((it) => {
      if (it.type === 'rect' || it.type === 'roundRect') {
        it.radius = r;
        it.type = r > 0 ? 'roundRect' : 'rect';
      }
    });
  });
  el.shapeRadius?.addEventListener('change', () => recordSvgHistory());
  el.shapeTextColor?.addEventListener('input', () =>
    applyToSelectedSvgItems((it) => {
      it.textColor = el.shapeTextColor.value;
      it.color = el.shapeTextColor.value;
    })
  );
  el.shapeTextColor?.addEventListener('change', () => recordSvgHistory());
  el.shapeFontSize?.addEventListener('input', () =>
    applyToSelectedSvgItems((it) => {
      it.fontSize = Math.max(9, Math.min(36, parseInt(el.shapeFontSize.value, 10) || 13));
    })
  );
  el.shapeFontSize?.addEventListener('change', () => recordSvgHistory());
  el.shapeText?.addEventListener('input', () =>
    applyToSelectedSvgItems((it) => {
      if (it.type === 'text') it.text = el.shapeText.value;
      else if (it.type !== 'pen' && it.type !== 'raw' && it.type !== 'line' && it.type !== 'arrow') it.label = el.shapeText.value;
    })
  );
  el.shapeText?.addEventListener('change', () => recordSvgHistory());

  el.svgRawInput?.addEventListener('change', () => {
    loadSvgMarkupIntoStudio(el.svgRawInput.value, state.svgStudio.editingRange);
  });

  // Pointer drawing, marquee multi-select, connector snapping & vertex editing on #svgDrawCanvas
  let svgDrawOp = null;
  const getCanvasPt = (e) => {
    const r = el.svgDrawCanvas.getBoundingClientRect();
    const w = parseFloat(el.svgDrawCanvas.getAttribute('width') || '680');
    const h = parseFloat(el.svgDrawCanvas.getAttribute('height') || '300');
    return {
      x: ((e.clientX - r.left) / Math.max(1, r.width)) * w,
      y: ((e.clientY - r.top) / Math.max(1, r.height)) * h,
    };
  };

  el.svgDrawCanvas?.addEventListener('contextmenu', (e) => {
    const targetEl = e.target instanceof Element ? e.target : null;
    if (targetEl?.classList?.contains('svg-vertex-handle')) {
      e.preventDefault();
    }
  });

  el.svgDrawCanvas?.addEventListener('dblclick', (e) => {
    const pt = getCanvasPt(e);
    for (let i = state.svgStudio.items.length - 1; i >= 0; i--) {
      const it = state.svgStudio.items[i];
      if (it.type !== 'pen' && it.type !== 'triangle') continue;
      const b = getSvgItemBounds(it, 6);
      if (b && pt.x >= b.x1 && pt.x <= b.x2 && pt.y >= b.y1 && pt.y <= b.y2) {
        state.svgStudio.selectedIds = [it.id];
        setSvgTool('vertices');
        return;
      }
    }
  });

  el.svgDrawCanvas?.addEventListener('pointerdown', (e) => {
    const pt = getCanvasPt(e);
    const tool = state.svgStudio.tool;
    const domTarget = e.target instanceof Element ? e.target : null;
    try {
      el.svgDrawCanvas.setPointerCapture?.(e.pointerId);
    } catch {}

    // 1. Vertex editing mode
    if (tool === 'vertices') {
      if (domTarget?.classList?.contains('svg-vertex-handle')) {
        const itemId = domTarget.getAttribute('data-vtx-item');
        const vtxIdx = parseInt(domTarget.getAttribute('data-vtx-idx') || '-1', 10);
        const it = state.svgStudio.items.find((x) => x.id === itemId);
        if (it && vtxIdx >= 0) {
          if (it.type === 'triangle' && !Array.isArray(it.points)) {
            it.points = [
              [(Math.min(it.x1, it.x2) + Math.max(it.x1, it.x2)) / 2, Math.min(it.y1, it.y2)],
              [Math.max(it.x1, it.x2), Math.max(it.y1, it.y2)],
              [Math.min(it.x1, it.x2), Math.max(it.y1, it.y2)],
            ];
          }
          if ((e.altKey || e.button === 2) && Array.isArray(it.points)) {
            const minPts = it.type === 'triangle' ? 3 : 2;
            if (it.points.length > minPts) {
              it.points.splice(vtxIdx, 1);
              recordSvgHistory();
              renderSvgStudioCanvas();
            }
            return;
          }
          svgDrawOp = { mode: 'vertex', item: it, vtxIdx, moved: false };
          return;
        }
      }
      if (domTarget?.classList?.contains('svg-mid-handle')) {
        const itemId = domTarget.getAttribute('data-mid-item');
        const afterIdx = parseInt(domTarget.getAttribute('data-mid-after') || '-1', 10);
        const it = state.svgStudio.items.find((x) => x.id === itemId);
        if (it && afterIdx >= 0) {
          if (it.type === 'triangle' && !Array.isArray(it.points)) {
            it.points = [
              [(Math.min(it.x1, it.x2) + Math.max(it.x1, it.x2)) / 2, Math.min(it.y1, it.y2)],
              [Math.max(it.x1, it.x2), Math.max(it.y1, it.y2)],
              [Math.min(it.x1, it.x2), Math.max(it.y1, it.y2)],
            ];
          }
          if (Array.isArray(it.points)) {
            const nextIdx = (afterIdx + 1) % it.points.length;
            const mx = (it.points[afterIdx][0] + it.points[nextIdx][0]) / 2;
            const my = (it.points[afterIdx][1] + it.points[nextIdx][1]) / 2;
            const insertIdx = afterIdx + 1;
            it.points.splice(insertIdx, 0, [mx, my]);
            svgDrawOp = { mode: 'vertex', item: it, vtxIdx: insertIdx, moved: true };
            renderSvgStudioCanvas();
            return;
          }
        }
      }
      // Click a pen/triangle to select it for vertex editing
      for (let i = state.svgStudio.items.length - 1; i >= 0; i--) {
        const it = state.svgStudio.items[i];
        if (it.type !== 'pen' && it.type !== 'triangle') continue;
        const b = getSvgItemBounds(it, 6);
        if (b && pt.x >= b.x1 && pt.x <= b.x2 && pt.y >= b.y1 && pt.y <= b.y2) {
          state.svgStudio.selectedIds = [it.id];
          syncPropsFromSvgSelection();
          renderSvgStudioCanvas();
          return;
        }
      }
      return;
    }

    // 2. Select mode (handles, Shift+Click multi-select, multi-move, marquee box)
    if (tool === 'select') {
      if (domTarget?.classList?.contains('svg-resize-handle')) {
        const handle = domTarget.getAttribute('data-handle');
        const itemId = domTarget.getAttribute('data-item-id');
        const it = state.svgStudio.items.find((x) => x.id === itemId);
        if (it && handle) {
          svgDrawOp = { mode: 'resize', item: it, handle, moved: false };
          return;
        }
      }

      let hitItem = null;
      for (let i = state.svgStudio.items.length - 1; i >= 0; i--) {
        const it = state.svgStudio.items[i];
        const b = getSvgItemBounds(it, 6);
        if (b && pt.x >= b.x1 && pt.x <= b.x2 && pt.y >= b.y1 && pt.y <= b.y2) {
          hitItem = it;
          break;
        }
      }

      if (hitItem) {
        const curSel = new Set(state.svgStudio.selectedIds || []);
        if (e.shiftKey) {
          if (curSel.has(hitItem.id)) curSel.delete(hitItem.id);
          else curSel.add(hitItem.id);
          state.svgStudio.selectedIds = Array.from(curSel);
        } else if (!curSel.has(hitItem.id)) {
          state.svgStudio.selectedIds = [hitItem.id];
        }
        syncPropsFromSvgSelection();
        const moveItems = state.svgStudio.items.filter((x) => state.svgStudio.selectedIds.includes(x.id));
        svgDrawOp = { mode: 'move', items: moveItems, lastX: pt.x, lastY: pt.y, moved: false };
      } else {
        const baseSel = e.shiftKey ? [...(state.svgStudio.selectedIds || [])] : [];
        if (!e.shiftKey) state.svgStudio.selectedIds = [];
        svgDrawOp = {
          mode: 'marquee',
          startX: pt.x,
          startY: pt.y,
          curX: pt.x,
          curY: pt.y,
          baseSel,
        };
      }
      renderSvgStudioCanvas();
      return;
    }

    // 3. Standalone text drop
    if (tool === 'text') {
      const textIt = {
        id: `s${state.svgStudio.nextId++}`,
        type: 'text',
        x: snapSvgCoord(pt.x),
        y: snapSvgCoord(pt.y),
        text: el.shapeText?.value.trim() || 'Etiqueta',
        textColor: el.shapeTextColor?.value || '#0f172a',
        color: el.shapeTextColor?.value || '#0f172a',
        fontSize: Math.max(9, Math.min(36, parseInt(el.shapeFontSize?.value, 10) || 14)),
      };
      state.svgStudio.items.push(textIt);
      state.svgStudio.selectedIds = [textIt.id];
      recordSvgHistory();
      renderSvgStudioCanvas();
      return;
    }

    // 4. Draw shapes / pen / magnetic connectors
    let startX = snapSvgCoord(pt.x);
    let startY = snapSvgCoord(pt.y);
    let fromId;
    let fromPort;
    if (tool === 'arrow' || tool === 'line') {
      const snapPort = findNearestConnectorPort(pt, new Set(), 22);
      if (snapPort) {
        startX = snapPort.x;
        startY = snapPort.y;
        fromId = snapPort.itemId;
        fromPort = snapPort.port;
      }
    }

    const r = Math.max(0, Math.min(40, parseInt(el.shapeRadius?.value, 10) || 10));
    const resolvedType = tool === 'rect' && r > 0 ? 'roundRect' : tool;
    const baseDraft = {
      id: `s${state.svgStudio.nextId++}`,
      type: resolvedType,
      radius: r,
      x1: startX,
      y1: startY,
      x2: startX,
      y2: startY,
      fromId,
      fromPort,
      points: [[startX, startY]],
      fill: el.shapeFill?.value || '#dbeafe',
      noFill: Boolean(el.shapeNoFill?.checked),
      stroke: el.shapeStroke?.value || '#1d4ed8',
      noStroke: Boolean(el.shapeNoStroke?.checked),
      strokeWidth: Math.max(1, parseFloat(el.shapeStrokeWidth?.value) || 2),
      strokeDash: el.shapeStrokeDash?.value || 'solid',
      textColor: el.shapeTextColor?.value || '#0f172a',
      fontSize: Math.max(9, Math.min(36, parseInt(el.shapeFontSize?.value, 10) || 13)),
      label: '',
    };
    svgDrawOp = { mode: 'draw', draft: baseDraft };
    renderSvgStudioCanvas(baseDraft);
  });

  el.svgDrawCanvas?.addEventListener('pointermove', (e) => {
    const pt = getCanvasPt(e);
    if (!svgDrawOp) {
      if (state.svgStudio.tool === 'arrow' || state.svgStudio.tool === 'line') {
        const hot = findNearestConnectorPort(pt, new Set(), 22);
        renderSvgStudioCanvas(null, { showPorts: true, hotPort: hot });
      }
      return;
    }

    if (svgDrawOp.mode === 'move') {
      const rawDx = pt.x - svgDrawOp.lastX;
      const rawDy = pt.y - svgDrawOp.lastY;
      if (Math.hypot(rawDx, rawDy) > 0.2) svgDrawOp.moved = true;
      const movingIds = new Set(svgDrawOp.items.map((x) => x.id));
      for (const it of svgDrawOp.items) {
        moveSvgStudioItem(it, rawDx, rawDy, movingIds);
      }
      svgDrawOp.lastX = pt.x;
      svgDrawOp.lastY = pt.y;
      renderSvgStudioCanvas();
      return;
    }

    if (svgDrawOp.mode === 'marquee') {
      svgDrawOp.curX = pt.x;
      svgDrawOp.curY = pt.y;
      const mx1 = Math.min(svgDrawOp.startX, pt.x);
      const my1 = Math.min(svgDrawOp.startY, pt.y);
      const mx2 = Math.max(svgDrawOp.startX, pt.x);
      const my2 = Math.max(svgDrawOp.startY, pt.y);
      const sel = new Set(svgDrawOp.baseSel);
      for (const it of state.svgStudio.items) {
        const b = getSvgItemBounds(it, 0);
        if (b && b.x1 <= mx2 && b.x2 >= mx1 && b.y1 <= my2 && b.y2 >= my1) {
          sel.add(it.id);
        }
      }
      state.svgStudio.selectedIds = Array.from(sel);
      renderSvgStudioCanvas(null, { marquee: { x1: mx1, y1: my1, x2: mx2, y2: my2 } });
      return;
    }

    if (svgDrawOp.mode === 'resize') {
      const it = svgDrawOp.item;
      const h = svgDrawOp.handle;
      const sx = snapSvgCoord(pt.x);
      const sy = snapSvgCoord(pt.y);
      svgDrawOp.moved = true;
      if (h === 'ep1' || h === 'ep2') {
        const excl = new Set([it.id]);
        const snapPort = findNearestConnectorPort(pt, excl, 22);
        if (h === 'ep1') {
          if (snapPort) {
            it.x1 = snapPort.x;
            it.y1 = snapPort.y;
            it.fromId = snapPort.itemId;
            it.fromPort = snapPort.port;
          } else {
            it.x1 = sx;
            it.y1 = sy;
            delete it.fromId;
            delete it.fromPort;
          }
        } else {
          if (snapPort) {
            it.x2 = snapPort.x;
            it.y2 = snapPort.y;
            it.toId = snapPort.itemId;
            it.toPort = snapPort.port;
          } else {
            it.x2 = sx;
            it.y2 = sy;
            delete it.toId;
            delete it.toPort;
          }
        }
        renderSvgStudioCanvas(null, { showPorts: true, hotPort: snapPort });
        return;
      }
      // Corner resize for shapes
      const minX = Math.min(it.x1, it.x2);
      const maxX = Math.max(it.x1, it.x2);
      const minY = Math.min(it.y1, it.y2);
      const maxY = Math.max(it.y1, it.y2);
      it.x1 = h.includes('w') ? Math.min(maxX - 16, sx) : minX;
      it.x2 = h.includes('e') ? Math.max(minX + 16, sx) : maxX;
      it.y1 = h.includes('n') ? Math.min(maxY - 16, sy) : minY;
      it.y2 = h.includes('s') ? Math.max(minY + 16, sy) : maxY;
      renderSvgStudioCanvas();
      return;
    }

    if (svgDrawOp.mode === 'vertex') {
      const it = svgDrawOp.item;
      if (Array.isArray(it.points) && it.points[svgDrawOp.vtxIdx]) {
        it.points[svgDrawOp.vtxIdx] = [snapSvgCoord(pt.x), snapSvgCoord(pt.y)];
        svgDrawOp.moved = true;
        renderSvgStudioCanvas();
      }
      return;
    }

    if (svgDrawOp.mode === 'draw') {
      const d = svgDrawOp.draft;
      if (d.type === 'pen') {
        const last = d.points[d.points.length - 1];
        if (!last || Math.hypot(pt.x - last[0], pt.y - last[1]) >= 2) {
          d.points.push([pt.x, pt.y]);
        }
        renderSvgStudioCanvas(d);
      } else if (d.type === 'arrow' || d.type === 'line') {
        const excl = d.fromId ? new Set([d.fromId]) : new Set();
        const snapPort = findNearestConnectorPort(pt, excl, 22);
        if (snapPort) {
          d.x2 = snapPort.x;
          d.y2 = snapPort.y;
          d.toId = snapPort.itemId;
          d.toPort = snapPort.port;
        } else {
          d.x2 = snapSvgCoord(pt.x);
          d.y2 = snapSvgCoord(pt.y);
          delete d.toId;
          delete d.toPort;
        }
        renderSvgStudioCanvas(d, { showPorts: true, hotPort: snapPort });
      } else {
        d.x2 = snapSvgCoord(pt.x);
        d.y2 = snapSvgCoord(pt.y);
        renderSvgStudioCanvas(d);
      }
    }
  });

  const finishSvgPointer = () => {
    if (!svgDrawOp) return;
    if (svgDrawOp.mode === 'move' || svgDrawOp.mode === 'resize' || svgDrawOp.mode === 'vertex') {
      if (svgDrawOp.moved) {
        if (svgDrawOp.mode === 'move' && el.shapeSnapGrid?.checked) {
          for (const it of svgDrawOp.items) {
            if (it.type === 'text') {
              it.x = snapSvgCoord(it.x);
              it.y = snapSvgCoord(it.y);
            } else if (SVG_CONNECTABLE_TYPES.has(it.type) && !Array.isArray(it.points)) {
              const dx = snapSvgCoord(it.x1) - it.x1;
              const dy = snapSvgCoord(it.y1) - it.y1;
              moveSvgStudioItem(it, dx, dy);
            }
          }
        }
        recordSvgHistory();
      }
      svgDrawOp = null;
      renderSvgStudioCanvas();
      return;
    }
    if (svgDrawOp.mode === 'marquee') {
      svgDrawOp = null;
      syncPropsFromSvgSelection();
      renderSvgStudioCanvas();
      return;
    }
    if (svgDrawOp.mode === 'draw') {
      const d = svgDrawOp.draft;
      if (d.type === 'pen') {
        if (d.points.length >= 2) {
          d.points = simplifyStrokePoints(d.points, 2.5);
          state.svgStudio.items.push(d);
          state.svgStudio.selectedIds = [d.id];
          recordSvgHistory();
        }
      } else {
        const span = Math.hypot(d.x2 - d.x1, d.y2 - d.y1);
        if (span < 6) {
          d.x2 = d.x1 + 140;
          d.y2 = d.type === 'line' || d.type === 'arrow' ? d.y1 : d.y1 + 64;
        }
        state.svgStudio.items.push(d);
        state.svgStudio.selectedIds = [d.id];
        recordSvgHistory();
      }
      svgDrawOp = null;
      renderSvgStudioCanvas();
    }
  };
  el.svgDrawCanvas?.addEventListener('pointerup', finishSvgPointer);
  el.svgDrawCanvas?.addEventListener('pointercancel', finishSvgPointer);

  // Studio keyboard shortcuts (Ctrl+Z, Ctrl+Y, Ctrl+D, Delete) while modal is open
  window.addEventListener('keydown', (e) => {
    if (!el.shapeModal || el.shapeModal.classList.contains('hidden')) return;
    const active = document.activeElement;
    const typingInField = active && (active.tagName === 'INPUT' || active.tagName === 'TEXTAREA' || active.tagName === 'SELECT');
    const mod = e.ctrlKey || e.metaKey;
    if (mod && !typingInField) {
      const k = e.key.toLowerCase();
      if (k === 'z' && !e.shiftKey) {
        e.preventDefault();
        restoreSvgHistoryAt(state.svgStudio.historyIdx - 1);
      } else if (k === 'y' || (k === 'z' && e.shiftKey)) {
        e.preventDefault();
        restoreSvgHistoryAt(state.svgStudio.historyIdx + 1);
      } else if (k === 'd') {
        e.preventDefault();
        duplicateSvgSelection();
      }
    } else if ((e.key === 'Delete' || e.key === 'Backspace') && !typingInField) {
      if (state.svgStudio.selectedIds.length) {
        e.preventDefault();
        deleteSelectedSvgItems();
      }
    }
  });

  el.btnCloseShapeModal?.addEventListener('click', () => el.shapeModal?.classList.add('hidden'));
  el.btnCancelShape?.addEventListener('click', () => el.shapeModal?.classList.add('hidden'));
  el.btnInsertShapeConfirm?.addEventListener('click', () => {
    const svg = buildShapeSvgFromModal();
    const editRange = state.svgStudio.editingRange;
    el.shapeModal?.classList.add('hidden');
    if (editRange && Number.isFinite(editRange.blockStart)) {
      const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
      lines.splice(editRange.blockStart, Math.max(1, editRange.blockEnd - editRange.blockStart + 1), svg);
      el.markdownEditor.value = lines.join('\n');
      state.svgStudio.editingRange = null;
      updateEditorAndPreview({ immediateHistory: true });
      showToast('Dibujo SVG actualizado en el documento', 'success');
    } else {
      insertMarkdownSnippetAtActiveCursor(`${svg}\n\nFigura: Descripción de la forma. {.Pie-de-Imagen}`, { mode: 'block' });
      showToast('Dibujo SVG insertado en Word y Markdown', 'success');
    }
  });

  // Assets drawer & batch Image <-> Base64 converters
  el.btnToggleAssets.addEventListener('click', () => el.assetsDrawer.classList.toggle('hidden'));
  el.btnCloseAssets.addEventListener('click', () => el.assetsDrawer.classList.add('hidden'));
  el.btnConvertImgsToBase64?.addEventListener('click', () => {
    const nextMd = buildStandaloneMarkdownWithEmbeddedMedia(el.markdownEditor.value);
    if (nextMd === el.markdownEditor.value) {
      showToast('No hay imágenes media/... pendientes por convertir a Base64', 'info');
      return;
    }
    el.markdownEditor.value = nextMd;
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Todas las imágenes convertidas a Base64 en el Markdown', 'success');
  });
  el.btnConvertBase64ToFiles?.addEventListener('click', () => {
    const nextMd = extractEmbeddedBase64ImagesFromMarkdown(el.markdownEditor.value);
    if (nextMd === el.markdownEditor.value) {
      showToast('No hay imágenes data:image/...;base64 en el Markdown', 'info');
      return;
    }
    el.markdownEditor.value = nextMd;
    refreshAssetsDrawer();
    updateEditorAndPreview({ immediateHistory: true });
    showToast('Imágenes Base64 extraídas a archivos media/...', 'success');
  });

  // View tabs & style badges toggle
  el.viewTabs.forEach((tab) => {
    tab.addEventListener('click', () => {
      el.viewTabs.forEach((t) => t.classList.remove('active'));
      tab.classList.add('active');
      el.workspace.classList.remove('view-split', 'view-editor', 'view-preview');
      el.workspace.classList.add(`view-${tab.dataset.view}`);
    });
  });

  if (el.chkShowStyleBadges) {
    document.body.classList.toggle('hide-style-badges', !el.chkShowStyleBadges.checked);
    el.chkShowStyleBadges.addEventListener('change', () => {
      document.body.classList.toggle('hide-style-badges', !el.chkShowStyleBadges.checked);
    });
  }

  // Find & Replace
  el.btnToggleFind.addEventListener('click', () => {
    el.findBar.classList.toggle('hidden');
    if (!el.findBar.classList.contains('hidden')) el.findInput.focus();
  });
  el.btnCloseFind.addEventListener('click', () => el.findBar.classList.add('hidden'));
  el.btnFindNext.addEventListener('click', findNextInEditor);
  el.btnReplaceOne.addEventListener('click', () => {
    const q = el.findInput.value;
    if (!q) return;
    const ta = el.markdownEditor;
    const sel = ta.value.slice(ta.selectionStart, ta.selectionEnd);
    if (sel.toLowerCase() === q.toLowerCase()) {
      const start = ta.selectionStart;
      ta.value = ta.value.slice(0, start) + el.replaceInput.value + ta.value.slice(ta.selectionEnd);
      ta.setSelectionRange(start, start + el.replaceInput.value.length);
      updateEditorAndPreview();
    }
    findNextInEditor();
  });
  el.btnReplaceAll.addEventListener('click', () => {
    const q = el.findInput.value;
    if (!q) return;
    const parts = el.markdownEditor.value.split(q);
    el.markdownEditor.value = parts.join(el.replaceInput.value);
    updateEditorAndPreview();
    showToast(`Reemplazadas ${parts.length - 1} ocurrencias`, 'info');
  });

  window.addEventListener(
    'keydown',
    (e) => {
      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();

      if (e.key === 'Escape') {
        if (el.slashMenu && !el.slashMenu.classList.contains('hidden')) {
          e.preventDefault();
          closeSlashMenu();
          return;
        }
        if (el.ctxMenu && !el.ctxMenu.classList.contains('hidden')) {
          e.preventDefault();
          hideContextMenu();
          return;
        }
        if (el.cmdPaletteModal && !el.cmdPaletteModal.classList.contains('hidden')) {
          e.preventDefault();
          closeCommandPalette();
          return;
        }
      }

      // Navigate active Slash menu (/) in either Markdown or Word
      if (state.slashState && el.slashMenu && !el.slashMenu.classList.contains('hidden')) {
        const len = state.slashState.items.length;
        if (len > 0) {
          if (e.key === 'ArrowDown') {
            e.preventDefault();
            state.slashState.activeIdx = (state.slashState.activeIdx + 1) % len;
            renderSlashMenuList();
            return;
          }
          if (e.key === 'ArrowUp') {
            e.preventDefault();
            state.slashState.activeIdx = (state.slashState.activeIdx - 1 + len) % len;
            renderSlashMenuList();
            return;
          }
          if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            const chosen = state.slashState.items[state.slashState.activeIdx] || state.slashState.items[0];
            if (chosen) applySlashCommand(chosen.id);
            return;
          }
        }
      }

      if (mod && e.shiftKey && key === 'p') {
        e.preventDefault();
        openCommandPalette();
        return;
      }
      if (mod && key === 'f') {
        e.preventDefault();
        el.findBar.classList.remove('hidden');
        el.findInput.focus();
        return;
      }
      if (mod && key === 'f1') {
        e.preventDefault();
        applyRibbonCollapsedState(!ribbonCollapsed, { flyout: false });
        return;
      }
      if (mod && key === 'e') {
        e.preventDefault();
        toggleEquationEditor();
        return;
      }

      // Unified Undo / Redo & rich text shortcuts across Word and Markdown
      const inIsolatedInput = Boolean(e.target?.closest?.('math-field, .find-bar, .modal-card'));
      if (mod && !inIsolatedInput) {
        if (key === 'z' && !e.shiftKey) {
          e.preventDefault();
          performUndo();
        } else if (key === 'y' || (key === 'z' && e.shiftKey)) {
          e.preventDefault();
          performRedo();
        } else if (key === 'b') {
          e.preventDefault();
          applyWrapToken('**');
        } else if (key === 'i') {
          e.preventDefault();
          applyWrapToken('*');
        } else if (key === 'u') {
          e.preventDefault();
          applyWrapToken('u');
        }
      }
    },
    true
  );

  // Paste clipboard images directly
  window.addEventListener('paste', async (e) => {
    const items = e.clipboardData?.items;
    if (!items) return;
    for (const item of items) {
      if (item.type.startsWith('image/')) {
        const blob = item.getAsFile();
        if (blob) {
          const key = await addImageFileToStore(blob);
          insertMarkdownSnippetAtActiveCursor(`![captura](${key}) {.Imagen}`, { mode: 'block' });
          showToast(`Captura pegada (${key})`, 'success');
          break;
        }
      }
    }
  });

  el.markdownEditor.addEventListener('focus', () => {
    state.lastEditorSide = 'markdown';
    state.activeWordLineRange = null;
  });
  el.markdownEditor.addEventListener('input', () => {
    scheduleEditorSync();
    if (!state.isSyncingEq) {
      syncEquationFromMarkdownCursor({ autoOpen: true, closeIfMissing: true });
    }
    detectSlashTriggerAndRender('markdown');
  });

  // Smart HTML -> Markdown conversion when pasting rich Word/Web content into Markdown editor
  el.markdownEditor.addEventListener('paste', (e) => {
    const items = Array.from(e.clipboardData?.items || []);
    if (items.some((it) => it.type.startsWith('image/'))) return;
    const htmlData = e.clipboardData?.getData('text/html') || '';
    if (htmlData && /<(?:h[1-6]|table|strong|b|em|i|ul|ol|li|a\s+href|blockquote|pre)\b/i.test(htmlData)) {
      const converted = htmlClipboardToMarkdown(htmlData);
      if (converted && converted.trim()) {
        e.preventDefault();
        insertAtCursor(el.markdownEditor, converted);
        updateEditorAndPreview({ immediateHistory: true });
        showToast('Contenido enriquecido convertido a Markdown al pegar', 'info', 2000);
      }
    }
  });
  el.markdownEditor.addEventListener('click', () => {
    syncEquationFromMarkdownCursor({ autoOpen: true, closeIfMissing: true });
    closeSlashMenu();
  });
  el.markdownEditor.addEventListener('keyup', (e) => {
    if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'PageUp', 'PageDown'].includes(e.key)) {
      syncEquationFromMarkdownCursor({ autoOpen: true, closeIfMissing: true });
      detectSlashTriggerAndRender('markdown');
    }
  });
  el.markdownEditor.addEventListener('select', () => syncEquationFromMarkdownCursor({ autoOpen: true, closeIfMissing: false }));

  // Equation editor wiring (Word Ribbon <-> Visual <-> LaTeX <-> Markdown <-> Word Preview)
  renderEqSymbolsGrid('basic');

  el.eqSymCatBtns.forEach((btn) => {
    btn.addEventListener('click', () => renderEqSymbolsGrid(btn.dataset.eqSymcat || 'basic'));
  });

  el.eqStructBtns.forEach((btn) => {
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      openEqStructurePopover(btn.dataset.eqStruct, btn);
    });
  });

  el.btnCloseStructPop?.addEventListener('click', closeEqStructurePopover);
  document.addEventListener('click', (e) => {
    if (
      el.eqStructPopover &&
      !el.eqStructPopover.classList.contains('hidden') &&
      !e.target.closest('#eqStructPopover') &&
      !e.target.closest('[data-eq-struct]')
    ) {
      closeEqStructurePopover();
    }
  });

  el.btnOpenEqFromRibbon?.addEventListener('click', () => toggleEquationEditor());
  el.btnCloseEqPanel?.addEventListener('click', () => {
    closeEqStructurePopover();
    setEqEditorOpen(false);
  });

  el.eqLatexInput?.addEventListener('input', () => {
    if (state.isSyncingEq) return;
    applyEquationEditToMarkdown(el.eqLatexInput.value, { from: 'latex' });
  });

  el.eqModeBtns.forEach((btn) => {
    btn.addEventListener('mousedown', (e) => {
      if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
    });
    btn.addEventListener('click', () => {
      const nextDisplay = btn.dataset.eqMode === 'block';
      if (state.activeEqDisplay === nextDisplay && state.activeEqRange) return;
      state.activeEqDisplay = nextDisplay;
      const tex = el.eqLatexInput?.value || '';
      applyEquationEditToMarkdown(tex, { from: 'mode', forceDisplay: nextDisplay });
    });
  });

  el.btnEqToggleModeTag?.addEventListener('click', () => {
    const nextDisplay = !state.activeEqDisplay;
    state.activeEqDisplay = nextDisplay;
    applyEquationEditToMarkdown(el.eqLatexInput?.value || '', { from: 'mode', forceDisplay: nextDisplay });
  });

  el.btnEqKeyboard?.addEventListener('click', () => {
    if (state.mathFieldEl && state.mathLiveStatus === 'ready') {
      state.mathFieldEl.focus();
      if (typeof state.mathFieldEl.executeCommand === 'function') {
        state.mathFieldEl.executeCommand('toggleVirtualKeyboard');
      }
    } else {
      showToast('El teclado virtual requiere MathLive; puedes usar las pestañas Símbolos y Estructuras.', 'info');
    }
  });

  el.btnEqClear?.addEventListener('click', () => {
    applyEquationEditToMarkdown('', { from: 'clear' });
    if (state.mathFieldEl && state.mathLiveStatus === 'ready') state.mathFieldEl.focus();
    else el.eqLatexInput?.focus();
  });

  el.btnEqNewAtCursor?.addEventListener('click', () => {
    insertNewEquationAtMarkdownCursor();
  });

  // Direct Word-side editing (Styles & Outline sidebar tabs + styles CRUD)
  initRulerMarginDrag();
  el.btnToggleOutlinePane?.addEventListener('click', () => {
    const isHidden = el.stylesSidePane?.classList.contains('hidden');
    if (isHidden || state.sideTab !== 'outline') {
      setSidePaneTab('outline');
      setStylesPaneOpen(true);
    } else {
      setStylesPaneOpen(false);
    }
  });
  el.btnToggleCommentsPane?.addEventListener('click', () => {
    const isHidden = el.stylesSidePane?.classList.contains('hidden');
    if (isHidden || state.sideTab !== 'comments') {
      setSidePaneTab('comments');
      setStylesPaneOpen(true);
    } else {
      setStylesPaneOpen(false);
    }
  });
  el.btnAddCommentQuick?.addEventListener('click', () => insertSpecialBlockTool('comment'));
  el.btnSaveSnapshotNow?.addEventListener('click', () => {
    saveManualSnapshot();
    showToast('Versión guardada en historial local (IndexedDB)', 'success', 2000);
  });
  el.sideTabBtns?.forEach((btn) => {
    btn.addEventListener('click', () => setSidePaneTab(btn.dataset.sideTab || 'styles'));
  });
  el.btnExpandAllSections?.addEventListener('click', () => {
    state.collapsedHeadings.clear();
    updateEditorAndPreview({ skipHistory: true });
    showToast('Todas las secciones expandidas', 'info', 1800);
  });
  el.btnOpenStylesFromRibbon?.addEventListener('click', () => {
    const isHidden = el.stylesSidePane?.classList.contains('hidden');
    if (isHidden || state.sideTab !== 'styles') {
      setSidePaneTab('styles');
      setStylesPaneOpen(true);
    } else {
      setStylesPaneOpen(false);
    }
  });
  el.btnCloseStylesPane?.addEventListener('click', () => setStylesPaneOpen(false));
  el.btnNewStyle?.addEventListener('click', () => openStyleModal(null));
  el.stylesFilterBtns.forEach((btn) => {
    btn.addEventListener('click', () => {
      state.stylesFilter = btn.dataset.stylesFilter || 'active';
      renderStylesSidePane();
    });
  });
  el.btnCloseStyleModal?.addEventListener('click', () => el.styleModal?.classList.add('hidden'));
  el.btnCancelStyleModal?.addEventListener('click', () => el.styleModal?.classList.add('hidden'));
  el.btnSaveStyleModal?.addEventListener('click', saveStyleModal);

  el.wordPreview?.addEventListener('pointerdown', (e) => {
    state.lastEditorSide = 'word';
    if (
      !state.isSyncingEq &&
      el.eqEditorPanel &&
      !el.eqEditorPanel.classList.contains('hidden') &&
      !e.target.closest?.('.word-eq-editable') &&
      !e.target.closest?.('.word-table-actions, .wt-col-bar, .wt-row-handle')
    ) {
      setEqEditorOpen(false);
    }
    const blk = e.target.closest?.('.word-block[data-block-start]');
    if (blk) {
      const bs = Number(blk.dataset.blockStart);
      const be = Number(blk.dataset.blockEnd ?? blk.dataset.blockStart);
      if (Number.isFinite(bs)) {
        state.activeWordLineRange = {
          lineStart: bs,
          lineEnd: Number.isFinite(be) ? be : bs,
          kind: blk.dataset.blockKind || 'raw',
        };
      }
    }
  });

  el.wordPreview?.addEventListener('focusin', (e) => {
    state.lastEditorSide = 'word';
    const editable = e.target.closest?.('.word-editable-text') || getSelectedWordTextBlocks()[0];
    if (editable) {
      state.activeWordLineRange = {
        lineStart: Number(editable.dataset.lineStart),
        lineEnd: Number(editable.dataset.lineEnd ?? editable.dataset.lineStart),
        kind: editable.dataset.blockKind || 'paragraph',
      };
      return;
    }
    const tableWrap = e.target.closest?.('.word-table-wrap');
    if (tableWrap) {
      state.activeWordLineRange = {
        lineStart: Number(tableWrap.dataset.lineStart),
        lineEnd: Number(tableWrap.dataset.lineEnd ?? tableWrap.dataset.lineStart),
        kind: 'table',
      };
    }
  });

  el.wordPreview?.addEventListener('input', (e) => {
    const selN = window.getSelection()?.anchorNode;
    const selEl = selN ? (selN.nodeType === Node.TEXT_NODE ? selN.parentElement : selN) : null;
    if (e.target.closest?.('.word-chrome-zone') || selEl?.closest?.('.word-chrome-zone')) return;
    const cell = e.target.closest?.('.word-table th, .word-table td');
    if (cell) {
      const tableWrap = cell.closest('.word-table-wrap');
      if (tableWrap) syncWordTableToMarkdown(tableWrap);
      return;
    }

    const selBlocks = getSelectedWordTextBlocks();
    const currentCount = el.wordPreview.children.length;
    if (selBlocks.length === 1 && currentCount === state.lastRenderedBlockCount) {
      syncWordEditableToMarkdown(selBlocks[0]);
      detectSlashTriggerAndRender('word', selBlocks[0]);
    } else {
      state.lastRenderedBlockCount = currentCount;
      syncAllWordBlocksToMarkdown();
      closeSlashMenu();
    }
  });

  // Clean plain-text & tabular TSV paste inside Word paragraphs, cells & selections
  document.addEventListener('copy', (e) => {
    if (document.activeElement === el.markdownEditor) return;
    const selCells = getSelectedTableCells();
    if (!selCells.length) return;
    const tsv = serializeSelectedCellsToTsv(selCells);
    state.lastTableClipboard = tsv;
    if (e.clipboardData) {
      e.preventDefault();
      e.clipboardData.setData('text/plain', tsv);
    }
    showToast('Datos de tabla copiados al portapapeles', 'success', 1600);
  });

  el.wordPreview?.addEventListener('paste', (e) => {
    const items = Array.from(e.clipboardData?.items || []);
    if (items.some((it) => it.type.startsWith('image/'))) return; // handled by window paste handler
    const plain = e.clipboardData?.getData('text/plain') || '';
    const htmlData = e.clipboardData?.getData('text/html') || '';
    const tabMatrix = parseTabularClipboardText(plain);
    const cell = e.target.closest?.('.word-table th[data-r], .word-table td[data-r]');
    const editable = e.target.closest?.('.word-editable-text');
    if (!cell && htmlData && /<(?:h[1-6]|table|strong|b|em|i|ul|ol|blockquote|pre)\b/i.test(htmlData)) {
      const converted = htmlClipboardToMarkdown(htmlData);
      if (converted && converted.trim()) {
        e.preventDefault();
        insertMarkdownSnippetAtActiveCursor(converted, { mode: 'block' });
        showToast('HTML enriquecido pegado como Markdown en Word', 'info', 2000);
        return;
      }
    }
    if (tabMatrix && (state.tableSelection?.tableWrap || cell || editable)) {
      e.preventDefault();
      if (state.tableSelection?.tableWrap) {
        const sRow = state.tableSelection.rows.size ? Math.min(...state.tableSelection.rows) : 0;
        const sCol = state.tableSelection.cols.size ? Math.min(...state.tableSelection.cols) : 0;
        applyTabularPasteToWord(tabMatrix, { tableWrap: state.tableSelection.tableWrap, startRow: sRow, startCol: sCol });
      } else if (cell) {
        applyTabularPasteToWord(tabMatrix, {
          tableWrap: cell.closest('.word-table-wrap'),
          startRow: Number(cell.dataset.r || 0),
          startCol: Number(cell.dataset.c || 0),
        });
      } else {
        applyTabularPasteToWord(tabMatrix);
      }
      return;
    }
    if (!cell && !editable) return;
    if (!plain) return;
    e.preventDefault();
    const normalized = plain.replace(/\r\n/g, '\n');
    if (cell) {
      document.execCommand('insertText', false, normalized.replace(/\n+/g, ' '));
      const tw = cell.closest('.word-table-wrap');
      if (tw) syncWordTableToMarkdown(tw);
      recordHistorySnapshot({ immediate: true });
      return;
    }
    const parts = normalized.split('\n');
    if (parts.length <= 1) {
      document.execCommand('insertText', false, normalized);
      syncWordEditableToMarkdown(editable);
      recordHistorySnapshot({ immediate: true });
    } else {
      document.execCommand('insertText', false, parts[0]);
      syncWordEditableToMarkdown(editable);
      const lineEnd = Number(editable.dataset.lineEnd ?? editable.dataset.lineStart);
      const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
      const extraLines = [];
      for (let i = 1; i < parts.length; i++) {
        if (parts[i].trim()) extraLines.push('', parts[i]);
      }
      if (extraLines.length) {
        lines.splice(lineEnd + 1, 0, ...extraLines);
        el.markdownEditor.value = lines.join('\n');
        updateEditorAndPreview({ immediateHistory: true });
      }
    }
  });

  el.wordPreview?.addEventListener('keydown', (e) => {
    // Clear selected rows/columns/whole table cells with Delete or Backspace
    const selCells = getSelectedTableCells();
    if (selCells.length > 0 && (e.key === 'Delete' || e.key === 'Backspace')) {
      const activeInCell = document.activeElement?.closest?.('.word-table th, .word-table td');
      if (!activeInCell || selCells.length > 1 || state.tableSelection?.mode !== 'rect') {
        e.preventDefault();
        const tableWrap = selCells[0].closest('.word-table-wrap');
        selCells.forEach((c) => {
          c.innerHTML = '';
        });
        if (tableWrap) syncWordTableToMarkdown(tableWrap);
        recordHistorySnapshot({ immediate: true });
        return;
      }
    }

    const cell = e.target.closest?.('.word-table th[data-r], .word-table td[data-r]');
    if (cell && e.key === 'Tab') {
      e.preventDefault();
      clearTableCellSelection();
      const tableWrap = cell.closest('.word-table-wrap');
      const cells = Array.from(tableWrap?.querySelectorAll('th[data-r][data-c], td[data-r][data-c]') || []);
      const idx = cells.indexOf(cell);
      const nextIdx = e.shiftKey ? idx - 1 : idx + 1;
      if (nextIdx >= 0 && nextIdx < cells.length) {
        cells[nextIdx].focus();
        selectElementContents(cells[nextIdx]);
      } else if (!e.shiftKey && idx === cells.length - 1 && tableWrap) {
        handleWordTableAction(tableWrap, 'add-row', { focusLastRowFirstCell: true });
      }
      return;
    }

    const editable = e.target.closest?.('.word-editable-text') || getSelectedWordTextBlocks()[0];
    if (!editable) return;

    // Tab / Shift+Tab indents/outdents bullet & numbered list items (levels 0..3)
    const kind = editable.dataset.blockKind || 'paragraph';
    if (e.key === 'Tab' && (kind === 'bullet' || kind === 'numbered')) {
      e.preventDefault();
      syncWordEditableToMarkdown(editable);
      const lineStart = Number(editable.dataset.lineStart);
      const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
      const cur = lines[lineStart] ?? '';
      const m = cur.match(/^(\s*)([-*]|\d+\.)(\s+.*)$/);
      if (m) {
        const curLevel = Math.min(3, Math.floor(m[1].length / 2));
        const nextLevel = e.shiftKey ? Math.max(0, curLevel - 1) : Math.min(3, curLevel + 1);
        lines[lineStart] = `${'  '.repeat(nextLevel)}${m[2]}${m[3]}`;
        el.markdownEditor.value = lines.join('\n');
        updateEditorAndPreview({ immediateHistory: true });
        const nextNode = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${lineStart}"]`);
        if (nextNode) {
          nextNode.focus();
          selectElementContents(nextNode);
        }
      }
      return;
    }

    // Backspace at caret offset 0 on an empty heading/list/quote converts it cleanly to Normal
    if (e.key === 'Backspace' && (kind === 'heading' || kind === 'bullet' || kind === 'numbered' || kind === 'quote')) {
      const sel = window.getSelection();
      const isEmptyText = !(editable.textContent || '').trim();
      const atStart = sel && sel.isCollapsed && sel.rangeCount > 0 && sel.getRangeAt(0).startOffset === 0;
      if (isEmptyText || atStart) {
        const lineStart = Number(editable.dataset.lineStart);
        if (isEmptyText) {
          e.preventDefault();
          const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');
          lines[lineStart] = '';
          el.markdownEditor.value = lines.join('\n');
          updateEditorAndPreview({ immediateHistory: true });
          const nextNode = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${lineStart}"]`);
          nextNode?.focus();
          return;
        }
      }
    }

    if (e.key === 'Enter' && !e.shiftKey) {
      const selBlocks = getSelectedWordTextBlocks();
      if (selBlocks.length > 1) return; // let native Enter replace multi-block selection and input handler syncs
      e.preventDefault();
      const kind = editable.dataset.blockKind || 'paragraph';
      const prefix = editable.dataset.mdPrefix || '';
      const suffix = editable.dataset.mdSuffix || '';

      let afterMd = '';
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0) {
        const range = sel.getRangeAt(0);
        if (editable.contains(range.endContainer)) {
          const tailRange = document.createRange();
          tailRange.setStart(range.endContainer, range.endOffset);
          tailRange.setEnd(editable, editable.childNodes.length);
          const frag = tailRange.extractContents();
          afterMd = domNodeToInlineMarkdown(frag).replace(/(<br>)+$/gi, '').trim();
        }
      }

      syncWordEditableToMarkdown(editable);
      const lineEnd = Number(editable.dataset.lineEnd ?? editable.dataset.lineStart);
      const lines = (el.markdownEditor.value || '').replace(/\r\n/g, '\n').split('\n');

      let insertLines;
      let nextLineIdx;
      if (kind === 'bullet' || kind === 'numbered') {
        insertLines = [`${prefix}${afterMd}${suffix}`];
        nextLineIdx = lineEnd + 1;
      } else {
        insertLines = ['', afterMd];
        nextLineIdx = lineEnd + 2;
      }

      lines.splice(lineEnd + 1, 0, ...insertLines);
      el.markdownEditor.value = lines.join('\n');
      state.wordDirtyNeedsReindex = false;
      updateEditorAndPreview({ immediateHistory: true });

      const nextNode = el.wordPreview?.querySelector(`.word-editable-text[data-line-start="${nextLineIdx}"]`);
      if (nextNode) {
        nextNode.focus();
        const r = document.createRange();
        r.setStart(nextNode, 0);
        r.collapse(true);
        const s = window.getSelection();
        s?.removeAllRanges();
        s?.addRange(r);
      }
    }
  });

  // Interactive image corner resizing (.word-img-grip) & dblclick reset + dblclick SVG to open Drawing Studio
  let activeImgResize = null;
  el.wordPreview?.addEventListener('dblclick', (e) => {
    const grip = e.target.closest('.word-img-grip');
    if (grip) {
      e.preventDefault();
      e.stopPropagation();
      const box = grip.closest('.word-img-box');
      if (!box) return;
      setMarkdownImageWidth(Number(box.dataset.imgLine), box.dataset.imgKind || 'img', 0);
      showToast('Imagen restaurada a su tamaño original', 'info', 1800);
      return;
    }
    const svgBox = e.target.closest('.word-img-box[data-img-kind="svg"]');
    if (svgBox) {
      e.preventDefault();
      e.stopPropagation();
      const blk = svgBox.closest('.word-block[data-block-start]');
      const svgEl = svgBox.querySelector('svg');
      if (blk && svgEl) {
        if (el.btnInsertShapeConfirm) el.btnInsertShapeConfirm.textContent = 'Actualizar en Documento';
        loadSvgMarkupIntoStudio(svgEl.outerHTML, {
          blockStart: Number(blk.dataset.blockStart),
          blockEnd: Number(blk.dataset.blockEnd ?? blk.dataset.blockStart),
        });
        el.shapeModal?.classList.remove('hidden');
      }
    }
  });

  // Rectangular cell drag-selection inside tables + image grip resize start
  el.wordPreview?.addEventListener('mousedown', (e) => {
    const grip = e.target.closest('.word-img-grip');
    if (grip) {
      e.preventDefault();
      e.stopPropagation();
      const box = grip.closest('.word-img-box');
      const mediaEl = box?.querySelector('img, svg');
      if (!box || !mediaEl) return;
      const startWidth = mediaEl.getBoundingClientRect().width || 240;
      activeImgResize = {
        box,
        mediaEl,
        startX: e.clientX,
        startWidth,
        finalWidth: Math.round(startWidth),
        lineIdx: Number(box.dataset.imgLine),
        kind: box.dataset.imgKind || 'img',
      };
      return;
    }

    const selHandle = e.target.closest('[data-wt-sel], .wt-col-resizer, .wt-hover-add-bubble');
    if (selHandle) return;
    const cell = e.target.closest('.word-table th[data-r][data-c], .word-table td[data-r][data-c]');
    if (cell && Math.abs(e.clientX - cell.getBoundingClientRect().right) <= 5) return;
    if (!cell) {
      if (state.tableSelection && !e.target.closest('.word-table-actions, [data-wt-fit]')) {
        clearTableCellSelection();
      }
      state.tableDragAnchor = null;
      return;
    }
    clearTableCellSelection();
    state.tableDragAnchor = {
      tableWrap: cell.closest('.word-table-wrap'),
      r: Number(cell.dataset.r),
      c: Number(cell.dataset.c),
    };
  });

  window.addEventListener('mousemove', (e) => {
    if (!activeImgResize) return;
    const deltaX = e.clientX - activeImgResize.startX;
    const maxW = Math.max(260, (el.wordPreview?.clientWidth || 700) - 96);
    const nextW = Math.round(Math.max(60, Math.min(maxW, activeImgResize.startWidth + deltaX)));
    activeImgResize.finalWidth = nextW;
    if (activeImgResize.mediaEl.tagName.toLowerCase() === 'svg') {
      activeImgResize.mediaEl.setAttribute('width', String(nextW));
      activeImgResize.mediaEl.removeAttribute('height');
    } else {
      activeImgResize.mediaEl.style.width = `${nextW}px`;
    }
  });

  el.wordPreview?.addEventListener('mouseover', (e) => {
    if (!state.tableDragAnchor || (e.buttons & 1) === 0) return;
    const cell = e.target.closest('.word-table th[data-r][data-c], .word-table td[data-r][data-c]');
    if (!cell) return;
    const tw = cell.closest('.word-table-wrap');
    if (tw !== state.tableDragAnchor.tableWrap) return;
    const r2 = Number(cell.dataset.r);
    const c2 = Number(cell.dataset.c);
    if (r2 === state.tableDragAnchor.r && c2 === state.tableDragAnchor.c) return;

    window.getSelection()?.removeAllRanges();
    const rMin = Math.min(state.tableDragAnchor.r, r2);
    const rMax = Math.max(state.tableDragAnchor.r, r2);
    const cMin = Math.min(state.tableDragAnchor.c, c2);
    const cMax = Math.max(state.tableDragAnchor.c, c2);
    const rows = new Set();
    const cols = new Set();
    for (let r = rMin; r <= rMax; r++) rows.add(r);
    for (let c = cMin; c <= cMax; c++) cols.add(c);
    selectTableCells(tw, { mode: 'rect', rows, cols });
  });

  window.addEventListener('mouseup', () => {
    state.tableDragAnchor = null;
    if (activeImgResize) {
      const { lineIdx, kind, finalWidth } = activeImgResize;
      activeImgResize = null;
      setMarkdownImageWidth(lineIdx, kind, finalWidth);
    }
  });

  // Drag & drop reordering for blocks (text, lists, headings, tables, images & SVGs)
  const clearWordDropIndicators = () => {
    el.wordPreview?.querySelectorAll('.word-block.drop-before, .word-block.drop-after, .word-block.is-dragging').forEach((n) => {
      n.classList.remove('drop-before', 'drop-after', 'is-dragging');
    });
  };

  el.wordPreview?.addEventListener('dragstart', (e) => {
    if (activeImgResize || e.target.closest('.word-img-grip')) {
      e.preventDefault();
      return;
    }
    const handle = e.target.closest('.word-drag-handle');
    const draggableMediaBlock = e.target.closest('.word-block[draggable="true"]');
    const block = handle ? handle.closest('.word-block') : draggableMediaBlock;
    if (!block || block.dataset.blockStart === undefined) return;

    state.draggedWordBlock = {
      start: Number(block.dataset.blockStart),
      end: Number(block.dataset.blockEnd ?? block.dataset.blockStart),
    };
    block.classList.add('is-dragging');
    if (e.dataTransfer) {
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', 'docxmd-block');
    }
  });

  el.wordPreview?.addEventListener('dragover', (e) => {
    if (!state.draggedWordBlock) return;
    const targetBlock = e.target.closest('.word-block[data-block-start]');
    if (!targetBlock) return;
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';

    const rect = targetBlock.getBoundingClientRect();
    const after = e.clientY > rect.top + rect.height / 2;
    el.wordPreview.querySelectorAll('.word-block.drop-before, .word-block.drop-after').forEach((n) => {
      if (n !== targetBlock) n.classList.remove('drop-before', 'drop-after');
    });
    targetBlock.classList.toggle('drop-before', !after);
    targetBlock.classList.toggle('drop-after', after);
  });

  el.wordPreview?.addEventListener('drop', (e) => {
    if (!state.draggedWordBlock) return;
    const targetBlock = e.target.closest('.word-block[data-block-start]');
    const src = state.draggedWordBlock;
    state.draggedWordBlock = null;
    if (!targetBlock) {
      clearWordDropIndicators();
      return;
    }
    e.preventDefault();
    const rect = targetBlock.getBoundingClientRect();
    const placeAfter = e.clientY > rect.top + rect.height / 2;
    const dstStart = Number(targetBlock.dataset.blockStart);
    const dstEnd = Number(targetBlock.dataset.blockEnd ?? dstStart);
    clearWordDropIndicators();
    moveMarkdownBlock(src.start, src.end, dstStart, dstEnd, placeAfter);
  });

  el.wordPreview?.addEventListener('dragend', () => {
    state.draggedWordBlock = null;
    clearWordDropIndicators();
  });

  el.btnUndo?.addEventListener('mousedown', (e) => {
    if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
  });
  el.btnRedo?.addEventListener('mousedown', (e) => {
    if (document.activeElement?.closest?.('#wordPreview')) e.preventDefault();
  });
  el.btnUndo?.addEventListener('click', () => {
    if (!performUndo()) showToast('No hay más cambios para deshacer', 'info', 2000);
  });
  el.btnRedo?.addEventListener('click', () => {
    if (!performRedo()) showToast('No hay más cambios para rehacer', 'info', 2000);
  });

  el.btnDownloadConverted?.addEventListener('click', async () => {
    const target = state.lastConvertedDownload;
    if (!target) return;
    try {
      if (target.ext === 'md') {
        const standalone = buildStandaloneMarkdownWithEmbeddedMedia(el.markdownEditor.value);
        downloadBlob(standalone, target.filename, 'text/markdown;charset=utf-8');
        showToast(`Markdown descargado: ${target.filename}`, 'success');
      } else {
        const bytes = await buildDocxFromMarkdown(el.markdownEditor.value, {
          mediaStore: state.mediaStore,
          preservedDrawings: state.preservedDrawings,
          styles: state.stylesRegistry,
          baseFontFamily: state.docFont,
          baseFontSizePt: state.docFontSizePt,
          pageLayout: state.pageLayout,
        });
        downloadBlob(
          bytes,
          target.filename,
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        );
        showToast(`Word descargado: ${target.filename}`, 'success');
      }
    } catch (err) {
      showToast(`Error descargando ${target.filename}: ${err.message}`, 'error');
    }
  });

  el.wordPreview?.addEventListener('focusout', (e) => {
    const nextFocused = e.relatedTarget;
    if (state.wordDirtyNeedsReindex && (!nextFocused || !el.wordPreview.contains(nextFocused))) {
      state.wordDirtyNeedsReindex = false;
      updateEditorAndPreview({ skipHistory: true });
    }
  });

  el.wordPreview?.addEventListener('click', (e) => {
    const blockHandle = e.target.closest('.word-drag-handle');
    if (blockHandle) {
      e.preventDefault();
      e.stopPropagation();
      const block = blockHandle.closest('.word-block');
      if (!block) return;
      el.wordPreview.querySelectorAll('.word-block-selected').forEach((n) => n.classList.remove('word-block-selected'));
      if (block.classList.contains('word-table-wrap')) {
        selectTableCells(block, { mode: 'table' });
        return;
      }
      clearTableCellSelection();
      block.classList.add('word-block-selected');
      const editable = block.querySelector('.word-editable-text') || (block.classList.contains('word-editable-text') ? block : null);
      if (editable) {
        editable.focus();
        const r = document.createRange();
        r.selectNodeContents(editable);
        const sel = window.getSelection();
        sel?.removeAllRanges();
        sel?.addRange(r);
        state.lastEditorSide = 'word';
        state.savedWordRange = r.cloneRange();
        state.activeWordLineRange = {
          lineStart: Number(editable.dataset.lineStart ?? block.dataset.blockStart ?? 0),
          lineEnd: Number(editable.dataset.lineEnd ?? editable.dataset.lineStart ?? block.dataset.blockEnd ?? 0),
          kind: editable.dataset.blockKind || 'paragraph',
        };
        syncFontRibbonFromCursor();
      } else {
        state.lastEditorSide = 'word';
        state.activeWordLineRange = {
          lineStart: Number(block.dataset.blockStart ?? 0),
          lineEnd: Number(block.dataset.blockEnd ?? block.dataset.blockStart ?? 0),
          kind: block.dataset.blockKind || 'raw',
        };
      }
      return;
    }

    el.wordPreview.querySelectorAll('.word-block-selected').forEach((n) => n.classList.remove('word-block-selected'));

    const collapseBtn = e.target.closest('[data-collapse-line]');
    if (collapseBtn) {
      e.preventDefault();
      e.stopPropagation();
      const lineNum = Number(collapseBtn.dataset.collapseLine);
      if (state.collapsedHeadings.has(lineNum)) state.collapsedHeadings.delete(lineNum);
      else state.collapsedHeadings.add(lineNum);
      renderWordPreview(el.markdownEditor.value);
      return;
    }

    const selHandle = e.target.closest('[data-wt-sel]');
    if (selHandle) {
      e.preventDefault();
      e.stopPropagation();
      const tableWrap = selHandle.closest('.word-table-wrap');
      const mode = selHandle.dataset.wtSel;
      if (!tableWrap) return;
      if (mode === 'table') {
        selectTableCells(tableWrap, { mode: 'table' });
      } else if (mode === 'col') {
        const col = Number(selHandle.dataset.col);
        const cols = new Set([col]);
        if (e.shiftKey && state.tableSelection?.tableWrap === tableWrap && state.tableSelection.cols.size) {
          const allCols = [...state.tableSelection.cols, col];
          for (let c = Math.min(...allCols); c <= Math.max(...allCols); c++) cols.add(c);
        }
        selectTableCells(tableWrap, { mode: 'col', cols });
      } else if (mode === 'row') {
        const row = Number(selHandle.dataset.row);
        const rows = new Set([row]);
        if (e.shiftKey && state.tableSelection?.tableWrap === tableWrap && state.tableSelection.rows.size) {
          const allRows = [...state.tableSelection.rows, row];
          for (let r = Math.min(...allRows); r <= Math.max(...allRows); r++) rows.add(r);
        }
        selectTableCells(tableWrap, { mode: 'row', rows });
      }
      return;
    }

    const fitBtn = e.target.closest('[data-wt-fit]');
    if (fitBtn) {
      e.preventDefault();
      e.stopPropagation();
      const tableWrap = fitBtn.closest('.word-table-wrap');
      if (tableWrap) applyTableLayoutMode(tableWrap, fitBtn.dataset.wtFit);
      return;
    }

    const wtBtn = e.target.closest('[data-wt-action]');
    if (wtBtn) {
      e.preventDefault();
      e.stopPropagation();
      const tableWrap = wtBtn.closest('.word-table-wrap');
      if (tableWrap) handleWordTableAction(tableWrap, wtBtn.dataset.wtAction);
      return;
    }

    const insBubble = e.target.closest('.wt-hover-add-bubble');
    if (insBubble) {
      e.preventDefault();
      e.stopPropagation();
      const tableWrap = insBubble.closest('.word-table-wrap');
      if (!tableWrap) return;
      if (insBubble.dataset.insertRow !== undefined) {
        handleWordTableAction(tableWrap, 'insert-row-at', { index: Number(insBubble.dataset.insertRow) });
      } else if (insBubble.dataset.insertCol !== undefined) {
        handleWordTableAction(tableWrap, 'insert-col-at', { index: Number(insBubble.dataset.insertCol) });
      }
      return;
    }

    const eqNode = e.target.closest('.word-eq-editable');
    if (!eqNode) return;
    e.preventDefault();
    const start = Number(eqNode.dataset.eqStart);
    const end = Number(eqNode.dataset.eqEnd);
    const display = eqNode.dataset.eqDisplay === 'true';
    if (!Number.isFinite(start) || !Number.isFinite(end)) return;
    openEquationAtRange({ start, end, display });
  });

  // Floating row/col/table toolbar actions
  el.wtSelectionFloat?.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-wt-float]');
    const sel = state.tableSelection;
    if (!btn || !sel?.tableWrap) return;
    const act = btn.dataset.wtFloat;
    const tw = sel.tableWrap;
    if (act === 'copy-sel') {
      handleClipboardCopy({ cut: false });
    } else if (act === 'del-sel') {
      handleWordTableAction(tw, sel.mode === 'row' ? 'del-row' : 'del-col');
    } else if (act === 'clear-sel') {
      handleWordTableAction(tw, 'clear-sel');
    } else if (act === 'del-table') {
      handleWordTableAction(tw, 'del-table');
    } else if (act === 'ins-before') {
      if (sel.mode === 'row') {
        const minR = Math.min(...sel.rows);
        handleWordTableAction(tw, 'insert-row-at', { index: Math.max(0, minR - 1) });
      } else if (sel.mode === 'col') {
        const minC = Math.min(...sel.cols);
        handleWordTableAction(tw, 'insert-col-at', { index: Math.max(0, minC) });
      }
    } else if (act === 'ins-after') {
      if (sel.mode === 'row') {
        const maxR = Math.max(...sel.rows);
        handleWordTableAction(tw, 'insert-row-at', { index: Math.max(0, maxR) });
      } else if (sel.mode === 'col') {
        const maxC = Math.max(...sel.cols);
        handleWordTableAction(tw, 'insert-col-at', { index: maxC + 1 });
      }
    }
  });

  // Table interactive hover '+' insert bubbles + free column border dragging
  (() => {
    let activeBubbleWrap = null;
    const clearHoverOverlay = (tw = activeBubbleWrap) => {
      if (!tw) return;
      tw.querySelectorAll('.wt-hover-add-bubble, .wt-hover-line-x, .wt-hover-line-y').forEach((n) => n.remove());
      if (tw === activeBubbleWrap) activeBubbleWrap = null;
    };

    el.wordPreview?.addEventListener('mousemove', (e) => {
      if (e.target.closest('.wt-hover-add-bubble')) return;
      const tw = e.target.closest('.word-table-wrap');
      const tbl = tw?.querySelector('.word-table');
      if (!tw || !tbl) {
        clearHoverOverlay();
        return;
      }
      if (activeBubbleWrap && activeBubbleWrap !== tw) clearHoverOverlay(activeBubbleWrap);

      const twR = tw.getBoundingClientRect();
      const tblR = tbl.getBoundingClientRect();
      const x = e.clientX;
      const y = e.clientY;
      const bodyTrs = Array.from(tbl.querySelectorAll('tbody tr'));
      const headerTr = tbl.querySelector('thead tr:not(.wt-col-bar)');

      // Check horizontal row boundaries (between header & first body row, between body rows, or below last)
      let rowHit = null;
      const rowCandidates = [];
      if (headerTr) rowCandidates.push({ y: headerTr.getBoundingClientRect().bottom, index: 0 });
      bodyTrs.forEach((tr, idx) => rowCandidates.push({ y: tr.getBoundingClientRect().bottom, index: idx + 1 }));
      for (const cand of rowCandidates) {
        if (Math.abs(y - cand.y) <= 7) {
          rowHit = cand;
          break;
        }
      }

      // Check vertical column dividers (left of col 0 or right edge of col 0..N-1)
      let colHit = null;
      const colThs = Array.from(tbl.querySelectorAll('thead tr:not(.wt-col-bar) th[data-c]'));
      if (colThs.length) {
        const firstR = colThs[0].getBoundingClientRect();
        if (Math.abs(x - firstR.left) <= 7) colHit = { x: firstR.left, index: 0 };
        if (!colHit) {
          for (let c = 0; c < colThs.length; c++) {
            const cr = colThs[c].getBoundingClientRect();
            if (Math.abs(x - cr.right) <= 7) {
              colHit = { x: cr.right, index: c + 1 };
              break;
            }
          }
        }
      }

      clearHoverOverlay(tw);
      if (!rowHit && !colHit) return;
      activeBubbleWrap = tw;

      if (rowHit) {
        const relY = rowHit.y - twR.top;
        const lineEl = document.createElement('div');
        lineEl.className = 'wt-hover-line-x';
        lineEl.style.top = `${Math.round(relY)}px`;
        lineEl.style.left = `${Math.round(tblR.left - twR.left)}px`;
        lineEl.style.width = `${Math.round(tblR.width)}px`;
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'wt-hover-add-bubble';
        b.textContent = '+';
        b.title = 'Insertar fila aquí';
        b.dataset.insertRow = String(rowHit.index);
        b.style.left = `${Math.round(tblR.left - twR.left - 11)}px`;
        b.style.top = `${Math.round(relY - 10)}px`;
        tw.appendChild(lineEl);
        tw.appendChild(b);
      } else if (colHit) {
        const relX = colHit.x - twR.left;
        const topY = tblR.top - twR.top;
        const lineEl = document.createElement('div');
        lineEl.className = 'wt-hover-line-y';
        lineEl.style.left = `${Math.round(relX)}px`;
        lineEl.style.top = `${Math.round(topY)}px`;
        lineEl.style.height = `${Math.round(tblR.height)}px`;
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'wt-hover-add-bubble';
        b.textContent = '+';
        b.title = 'Insertar columna aquí';
        b.dataset.insertCol = String(colHit.index);
        b.style.left = `${Math.round(relX - 10)}px`;
        b.style.top = `${Math.round(topY - 11)}px`;
        tw.appendChild(lineEl);
        tw.appendChild(b);
      }
    });

    el.wordPreview?.addEventListener('mouseleave', () => clearHoverOverlay());

    el.wordPreview?.addEventListener('mousedown', (e) => {
      const resizer = e.target.closest('.wt-col-resizer[data-wt-resize-col]');
      let targetColIdx = resizer ? Number(resizer.dataset.wtResizeCol) : NaN;
      const cell = e.target.closest('.word-table th[data-c], .word-table td[data-c]');
      if (!Number.isFinite(targetColIdx) && cell) {
        const r = cell.getBoundingClientRect();
        if (Math.abs(e.clientX - r.right) <= 5) targetColIdx = Number(cell.dataset.c);
      }
      if (!Number.isFinite(targetColIdx)) return;

      const tw = e.target.closest('.word-table-wrap');
      const tbl = tw?.querySelector('.word-table');
      if (!tw || !tbl) return;
      e.preventDefault();
      e.stopPropagation();

      const colHandles = Array.from(tbl.querySelectorAll('.wt-col-handle'));
      const curCols = colHandles.map((th) => Math.max(44, Math.round(th.getBoundingClientRect().width || 110)));
      tbl.classList.remove('wt-fit-window', 'wt-fit-content');
      tbl.classList.add('wt-fit-fixed');
      let cg = tbl.querySelector('colgroup');
      if (!cg) {
        cg = document.createElement('colgroup');
        tbl.prepend(cg);
      }
      cg.innerHTML = `<col style="width:24px" />${curCols.map((w) => `<col style="width:${w}px" />`).join('')}`;
      tbl.style.width = `${24 + curCols.reduce((a, b) => a + b, 0)}px`;
      const colNodes = cg.querySelectorAll('col');
      const targetColEl = colNodes[targetColIdx + 1];
      const startW = curCols[targetColIdx];
      const startX = e.clientX;
      resizer?.classList.add('dragging');

      const onMove = (ev) => {
        const nw = Math.max(44, Math.min(720, Math.round(startW + (ev.clientX - startX))));
        curCols[targetColIdx] = nw;
        if (targetColEl) targetColEl.style.width = `${nw}px`;
        tbl.style.width = `${24 + curCols.reduce((a, b) => a + b, 0)}px`;
      };

      const onUp = () => {
        resizer?.classList.remove('dragging');
        document.removeEventListener('mousemove', onMove);
        document.removeEventListener('mouseup', onUp);
        applyTableLayoutMode(tw, 'fixed', curCols);
        showToast(`Ancho columna ${targetColIdx + 1}: ${curCols[targetColIdx]} px`, 'info', 1600);
      };

      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onUp);
    });
  })();

  // Context Menus (Word blocks/tables/images/equations, Markdown editor, and Document tabs)
  el.wordPreview?.addEventListener('contextmenu', (e) => {
    const cell = e.target.closest('.word-table th[data-r][data-c], .word-table td[data-r][data-c]');
    const tableWrap = e.target.closest('.word-table-wrap');
    if (tableWrap) {
      e.preventDefault();
      const colIdx = cell ? Number(cell.dataset.c) : 0;
      const rowIdx = cell ? Number(cell.dataset.r) : 0;
      showContextMenu(e.clientX, e.clientY, [
        { label: '+ Añadir fila debajo', onClick: () => handleWordTableAction(tableWrap, 'add-row') },
        { label: '- Eliminar última fila', onClick: () => handleWordTableAction(tableWrap, 'del-row') },
        { label: '+ Añadir columna', onClick: () => handleWordTableAction(tableWrap, 'add-col') },
        { label: '- Eliminar última columna', onClick: () => handleWordTableAction(tableWrap, 'del-col') },
        { type: 'sep' },
        { label: 'Alinear columna Izquierda', onClick: () => setWordTableColumnAlignment(tableWrap, colIdx, 'left') },
        { label: 'Alinear columna Centro', onClick: () => setWordTableColumnAlignment(tableWrap, colIdx, 'center') },
        { label: 'Alinear columna Derecha', onClick: () => setWordTableColumnAlignment(tableWrap, colIdx, 'right') },
        ...(cell
          ? [
              { type: 'sep' },
              { label: '⊞ Unir con celda derecha', onClick: () => mergeOrSplitTableCell(tableWrap, rowIdx, colIdx, 'merge-right') },
              { label: '⬍ Unir con celda inferior', onClick: () => mergeOrSplitTableCell(tableWrap, rowIdx, colIdx, 'merge-down') },
              { label: '⊟ Dividir celda combinada', onClick: () => mergeOrSplitTableCell(tableWrap, rowIdx, colIdx, 'split') },
              { type: 'sep' },
              { label: '🎨 Sombreado Azul suave', onClick: () => setTableCellBgColor(tableWrap, rowIdx, colIdx, '#DBEAFE') },
              { label: '🎨 Sombreado Verde suave', onClick: () => setTableCellBgColor(tableWrap, rowIdx, colIdx, '#DCFCE7') },
              { label: '🎨 Sombreado Amarillo suave', onClick: () => setTableCellBgColor(tableWrap, rowIdx, colIdx, '#FEF3C7') },
              { label: '🧹 Quitar sombreado de celda', onClick: () => setTableCellBgColor(tableWrap, rowIdx, colIdx, null) },
            ]
          : []),
        { type: 'sep' },
        { label: 'Seleccionar esta fila', onClick: () => selectTableCells(tableWrap, { mode: 'row', rows: new Set([rowIdx]) }) },
        { label: 'Seleccionar esta columna', onClick: () => selectTableCells(tableWrap, { mode: 'col', cols: new Set([colIdx]) }) },
        { label: 'Seleccionar toda la tabla', onClick: () => selectTableCells(tableWrap, { mode: 'table' }) },
      ]);
      return;
    }

    const imgBox = e.target.closest('.word-img-box');
    if (imgBox) {
      e.preventDefault();
      const lIdx = Number(imgBox.dataset.imgLine);
      const kind = imgBox.dataset.imgKind || 'img';
      const items = [
        { label: 'Tamaño pequeño (220px)', onClick: () => setMarkdownImageWidth(lIdx, kind, 220) },
        { label: 'Tamaño mediano (360px)', onClick: () => setMarkdownImageWidth(lIdx, kind, 360) },
        { label: 'Tamaño grande (520px)', onClick: () => setMarkdownImageWidth(lIdx, kind, 520) },
        { label: 'Restaurar tamaño original', onClick: () => setMarkdownImageWidth(lIdx, kind, 0) },
        { type: 'sep' },
      ];
      if (kind === 'svg') {
        const blk = imgBox.closest('.word-block[data-block-start]');
        const svgEl = imgBox.querySelector('svg');
        items.push({
          label: '✏ Editar en Lienzo de Dibujo SVG',
          onClick: () => {
            if (!blk || !svgEl) return;
            if (el.btnInsertShapeConfirm) el.btnInsertShapeConfirm.textContent = 'Actualizar en Documento';
            loadSvgMarkupIntoStudio(svgEl.outerHTML, {
              blockStart: Number(blk.dataset.blockStart),
              blockEnd: Number(blk.dataset.blockEnd ?? blk.dataset.blockStart),
            });
            el.shapeModal?.classList.remove('hidden');
          },
        });
        items.push({ label: 'Convertir Shape SVG a PNG Base64', onClick: () => convertSvgToPngBase64AtLine(lIdx) });
      } else {
        items.push({ label: 'Convertir imagen ↔ Base64 en Markdown', onClick: () => toggleImageBase64AtLine(lIdx) });
      }
      showContextMenu(e.clientX, e.clientY, items);
      return;
    }

    const eqNode = e.target.closest('.word-eq-editable');
    if (eqNode) {
      e.preventDefault();
      const start = Number(eqNode.dataset.eqStart);
      const end = Number(eqNode.dataset.eqEnd);
      const display = eqNode.dataset.eqDisplay === 'true';
      showContextMenu(e.clientX, e.clientY, [
        { label: 'Editar en Editor de Ecuaciones', onClick: () => openEquationAtRange({ start, end, display }) },
        {
          label: display ? 'Convertir a En línea ($...$)' : 'Convertir a Profesional ($$...$$)',
          onClick: () => {
            openEquationAtRange({ start, end, display });
            state.activeEqDisplay = !display;
            applyEquationEditToMarkdown(el.eqLatexInput?.value || '', { from: 'mode', forceDisplay: !display });
          },
        },
      ]);
      return;
    }

    const editable = e.target.closest('.word-editable-text');
    if (editable) {
      e.preventDefault();
      const items = [
        { label: 'Negrita', shortcut: 'Ctrl+B', onClick: () => applyWrapToken('**') },
        { label: 'Cursiva', shortcut: 'Ctrl+I', onClick: () => applyWrapToken('*') },
        { label: 'Subrayado', shortcut: 'Ctrl+U', onClick: () => applyWrapToken('u') },
        { label: 'Tachado', onClick: () => applyWrapToken('~~') },
        { type: 'sep' },
        { label: 'Texto en Rojo', onClick: () => applyTextColorToSelection('#c00000') },
        { label: 'Texto en Verde', onClick: () => applyTextColorToSelection('#008000') },
        { label: 'Quitar color de texto', onClick: () => applyTextColorToSelection('clear') },
        { type: 'sep' },
        { label: 'Estilo: Normal', onClick: () => applyWordStyleToSelection('Normal') },
        { label: 'Estilo: Normal Rev (Rojo)', onClick: () => applyWordStyleToSelection('Normal-Rev') },
        { label: 'Estilo: Normal OK (Verde)', onClick: () => applyWordStyleToSelection('Normal-OK') },
        { label: 'Estilo: Título 1 numerado (# 1.)', onClick: () => applyWordStyleToSelection('Titulo1-Num') },
        { label: 'Estilo: Título 2 numerado (## 1.1.)', onClick: () => applyWordStyleToSelection('Titulo2-Num') },
        { label: 'Estilo: Título 3 numerado (### 1.1.1.)', onClick: () => applyWordStyleToSelection('Titulo3-Num') },
        { label: 'Estilo: Título 1 (sin número)', onClick: () => applyWordStyleToSelection('Titulo1') },
        { label: 'Estilo: Título 2 (sin número)', onClick: () => applyWordStyleToSelection('Titulo2') },
      ];
      const collapseBtn = editable.closest('.word-block')?.querySelector('[data-collapse-line]');
      if (collapseBtn) {
        const lineNum = Number(collapseBtn.dataset.collapseLine);
        items.push({ type: 'sep' });
        items.push({
          label: state.collapsedHeadings.has(lineNum) ? 'Expandir sección' : 'Contraer sección',
          onClick: () => {
            if (state.collapsedHeadings.has(lineNum)) state.collapsedHeadings.delete(lineNum);
            else state.collapsedHeadings.add(lineNum);
            renderWordPreview(el.markdownEditor.value);
          },
        });
      }
      showContextMenu(e.clientX, e.clientY, items);
    }
  });

  el.markdownEditor?.addEventListener('contextmenu', (e) => {
    e.preventDefault();
    showContextMenu(e.clientX, e.clientY, [
      { label: 'Negrita (**texto**)', shortcut: 'Ctrl+B', onClick: () => applyWrapToken('**') },
      { label: 'Cursiva (*texto*)', shortcut: 'Ctrl+I', onClick: () => applyWrapToken('*') },
      { label: 'Subrayado (<u>...</u>)', shortcut: 'Ctrl+U', onClick: () => applyWrapToken('u') },
      { label: 'Tachado (~~...~~)', onClick: () => applyWrapToken('~~') },
      { type: 'sep' },
      { label: 'Insertar Tabla', onClick: () => el.btnInsertTable?.click() },
      { label: 'Insertar Ecuación', shortcut: 'Ctrl+E', onClick: () => insertNewEquationAtMarkdownCursor() },
      { label: 'Buscar y reemplazar', shortcut: 'Ctrl+F', onClick: () => el.btnToggleFind?.click() },
    ]);
  });

  el.docTabsBar?.addEventListener('contextmenu', (e) => {
    const tabEl = e.target.closest('[data-tab-id]');
    if (!tabEl) return;
    e.preventDefault();
    const tabId = tabEl.dataset.tabId;
    const tab = state.tabs.find((t) => t.id === tabId);
    if (!tab) return;
    showContextMenu(e.clientX, e.clientY, [
      {
        label: 'Renombrar pestaña',
        onClick: () => {
          const next = window.prompt('Nuevo nombre del documento:', tab.docName);
          if (next && next.trim()) {
            tab.docName = next.trim().replace(/\.(docx|md|zip)$/i, '');
            if (tab.id === state.activeTabId) {
              state.docName = tab.docName;
              if (el.docNameBadge) el.docNameBadge.textContent = state.docName;
            }
            renderDocTabs();
          }
        },
      },
      {
        label: 'Duplicar pestaña',
        onClick: () => {
          snapshotActiveTab();
          openDocumentInNewOrCurrentTab({
            docName: `${tab.docName}_copia`,
            markdown: tab.markdown,
            mediaStore: { ...tab.mediaStore },
            preservedDrawings: { ...tab.preservedDrawings },
            forceNewTab: true,
          });
        },
      },
      { type: 'sep' },
      {
        label: 'Cerrar pestaña',
        danger: true,
        onClick: () => closeTab(tabId),
      },
    ]);
  });

  initSplitter();
  initScrollSync();

  // Seed initial editable document showcasing every Word style + LaTeX + SVG shape
  el.markdownEditor.value = `# Manual Técnico Bidireccional {.Titulo}

# 1. Planteamiento y Formulación

Este párrafo tiene estilo Normal con fórmula en línea $E = mc^2$ y formato **negrita** o *cursiva*.

Este párrafo usa estilo Normal Rev (fuente en ROJO) pendiente de validación. {.Normal-Rev}

Este párrafo usa estilo Normal OK (fuente en VERDE) ya revisado y aprobado. {.Normal-OK}

$$
\\int_{-\\infty}^{\\infty} e^{-x^2}\\,dx = \\sqrt{\\pi}
$$

## 1.1. Listas con estados de revisión

- Elemento estándar con estilo Párrafo lista.
- Elemento que requiere corrección (ROJO). {.Parrafo-lista-Rev}
- Elemento validado correctamente (VERDE). {.Parrafo-lista-OK}

1. Primer paso con Párrafo numerado.
1. Segundo paso en revisión (ROJO). {.Parrafo-numerado-Rev}
1. Tercer paso aprobado (VERDE). {.Parrafo-numerado-OK}

### 1.1.1. Tablas y Shapes SVG embebidos

| Variable | Expresión LaTeX | Estado |
| --- | --- | --- |
| Gradiente | $\\nabla f(x,y)$ | OK |
| Laplaciano | $\\Delta u = \\nabla^2 u$ | Revisar |

Tabla 1: Resumen de operadores diferenciales. {.Pie-de-Tabla}

<svg xmlns="http://www.w3.org/2000/svg" class="docx-shape" width="320" height="78" viewBox="0 0 320 78"><rect x="3" y="3" width="314" height="72" rx="12" ry="12" fill="#dbeafe" stroke="#1d4ed8" stroke-width="2"/><text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" fill="#0f172a" font-family="Segoe UI, sans-serif" font-size="13" font-weight="600">Shape SVG: Word ↔ Markdown</text></svg>

Figura 1: Shape SVG embebido editable que se exporta a Word. {.Pie-de-Imagen}
`;

  const seedTab = createTabData({
    docName: state.docName,
    markdown: el.markdownEditor.value,
    mediaStore: state.mediaStore,
    preservedDrawings: state.preservedDrawings,
    stylesRegistry: state.stylesRegistry,
    lastConvertedDownload: state.lastConvertedDownload,
  });
  state.tabs = [seedTab];
  state.activeTabId = seedTab.id;
  renderDocTabs();

  applyDocumentBaseTypography(state.docFont, state.docFontSizePt);
  applyWordPageLayout();
  refreshAssetsDrawer();
  initHistory();
  window.addEventListener('load', () => {
    updateEditorAndPreview({ skipHistory: true });
    applyWordPageLayout();
  });
  updateEditorAndPreview({ skipHistory: true });
  renderWordRulers();
  warmVendorKatexCss();

  // Restore saved workspace from IndexedDB asynchronously (without blocking initial seed)
  restoreWorkspaceFromIndexedDb().then((restored) => {
    if (restored) showToast('Sesión anterior recuperada desde almacenamiento local (IndexedDB)', 'info', 2500);
  });

  el.markdownEditor?.addEventListener('blur', () => {
    syncHiddenStylesInMarkdownEditor();
  });

  // TOC jump, comment chip, footnote jump, section layout activation, and Find cleanup hooks
  el.wordPreview?.addEventListener('click', (e) => {
    const sbPill = e.target.closest('.word-section-break[data-target-section]');
    if (sbPill) {
      state.activeSectionIdx = Number(sbPill.dataset.targetSection) || 0;
      applyWordPageLayout();
      showToast(`Sección ${state.activeSectionIdx + 1} seleccionada para disposición de página`, 'info', 1800);
      return;
    }
    const secFrame = e.target.closest('.word-section-frame[data-section-idx]');
    if (secFrame) {
      const idx = Number(secFrame.dataset.sectionIdx) || 0;
      if (state.activeSectionIdx !== idx) {
        state.activeSectionIdx = idx;
        applyWordPageLayout();
      }
    }
    const tocLink = e.target.closest('.word-toc-item[data-jump-line]');
    if (tocLink) {
      e.preventDefault();
      const ln = Number(tocLink.dataset.jumpLine);
      const target = el.wordPreview?.querySelector(`.word-block[data-block-end="${ln}"], .word-editable-text[data-line-start="${ln}"]`);
      target?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    const cmChip = e.target.closest('.word-comment-chip');
    if (cmChip) {
      setSidePaneTab('comments');
      setStylesPaneOpen(true);
      return;
    }
    const fnRef = e.target.closest('.word-fn-ref[data-fn-id]');
    if (fnRef) {
      e.preventDefault();
      const fnEl = el.wordPreview?.querySelector(`#word-fn-${CSS.escape(fnRef.dataset.fnId)}`);
      fnEl?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  });
  el.btnCloseFind?.addEventListener('click', clearWordFindHighlights);
  el.findInput?.addEventListener('input', () => {
    if (!el.findInput.value) clearWordFindHighlights();
  });
}

initEvents();
