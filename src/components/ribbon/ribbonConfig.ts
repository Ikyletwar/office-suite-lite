import { CMD } from "../../core/commands";
import type { AppKind } from "../../core/bridge";

export interface BtnControl {
  kind: "button";
  id: string;
  label: string;
  icon: string;
  size?: "normal" | "large";
  accent?: boolean;
}
export interface ToggleControl {
  kind: "toggle";
  id: string;
  label: string;
  icon: string;
  state: string;
}
export interface SelectControl {
  kind: "select";
  id: string;
  label: string;
  state: string;
  width?: number;
  options: Array<{ value: string; label: string }>;
}
export interface ColorControl {
  kind: "color";
  id: string;
  label: string;
  icon: string;
  state: string;
}
export interface GridControl {
  kind: "grid";
  id: string;
  label: string;
}
export type Control = BtnControl | ToggleControl | SelectControl | ColorControl | GridControl;

export interface RibbonGroup {
  label: string;
  controls: Control[];
}

export interface RibbonTab {
  id: string;
  label: string;
  groups: RibbonGroup[];
}

const btn = (id: string, label: string, icon: string, size: "normal" | "large" = "normal"): BtnControl => ({
  kind: "button",
  id,
  label,
  icon,
  size
});
const toggle = (id: string, label: string, icon: string, state: string): ToggleControl => ({
  kind: "toggle",
  id,
  label,
  icon,
  state
});
const select = (
  id: string,
  label: string,
  state: string,
  options: Array<{ value: string; label: string }>,
  width = 120
): SelectControl => ({ kind: "select", id, label, state, options, width });
const color = (id: string, label: string, icon: string, state: string): ColorControl => ({
  kind: "color",
  id,
  label,
  icon,
  state
});

const FONTS = [
  "Calibri",
  "Cambria",
  "Arial",
  "Times New Roman",
  "Georgia",
  "Verdana",
  "Courier New",
  "Tahoma"
].map((f) => ({ value: f, label: f }));

const SIZES = ["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "40", "48"].map((s) => ({
  value: s,
  label: s
}));

const WORD_TABS: RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        label: "Clipboard",
        controls: [
          btn(CMD.paste, "Paste", "📋", "large"),
          btn(CMD.cut, "Cut", "✂"),
          btn(CMD.copy, "Copy", "⧉"),
          btn(CMD.undo, "Undo", "↶"),
          btn(CMD.redo, "Redo", "↷")
        ]
      },
      {
        label: "Font",
        controls: [
          select(CMD.wFont, "Font", "fontFamily", FONTS, 132),
          select(CMD.wSize, "Size", "fontSize", SIZES, 62),
          btn(CMD.wGrow, "A+", "A＋"),
          btn(CMD.wShrink, "A−", "A－"),
          toggle(CMD.wBold, "Bold", "B", "bold"),
          toggle(CMD.wItalic, "Italic", "I", "italic"),
          toggle(CMD.wUnderline, "Underline", "U", "underline"),
          toggle(CMD.wStrike, "Strike", "S", "strike"),
          color(CMD.wColor, "Font Color", "A", "color"),
          color(CMD.wHighlight, "Highlight", "▨", "highlight")
        ]
      },
      {
        label: "Paragraph",
        controls: [
          toggle(CMD.wLeft, "Align Left", "≡", "alignLeft"),
          toggle(CMD.wCenter, "Center", "≣", "alignCenter"),
          toggle(CMD.wRight, "Align Right", "≡", "alignRight"),
          toggle(CMD.wJustify, "Justify", "☰", "alignJustify"),
          toggle(CMD.wBullet, "Bullets", "•", "bullet"),
          toggle(CMD.wOrdered, "Numbering", "1.", "ordered")
        ]
      },
      {
        label: "Styles",
        controls: [
          btn(CMD.wNormal, "Normal", "Aa", "large"),
          btn(CMD.wH1, "Heading 1", "H1", "large"),
          btn(CMD.wH2, "Heading 2", "H2", "large"),
          btn(CMD.wH3, "Heading 3", "H3", "large")
        ]
      }
    ]
  },
  {
    id: "insert",
    label: "Insert",
    groups: [
      {
        label: "Tables",
        controls: [btn(CMD.wTable, "Table", "▦", "large")]
      },
      {
        label: "Illustrations",
        controls: [btn(CMD.wImage, "Pictures", "🖼", "large")]
      },
      {
        label: "Pages",
        controls: [btn(CMD.wPageBreak, "Page Break", "⤓", "large"), btn(CMD.wHr, "Horizontal Line", "—", "large")]
      }
    ]
  },
  {
    id: "layout",
    label: "Layout",
    groups: [
      {
        label: "Page Setup",
        controls: [
          select(CMD.wMargins, "Margins", "margin", [
            { value: "0.5", label: "Narrow" },
            { value: "1", label: "Normal" },
            { value: "1.5", label: "Wide" }
          ], 96),
          select(CMD.wOrient, "Orientation", "orientation", [
            { value: "portrait", label: "Portrait" },
            { value: "landscape", label: "Landscape" }
          ], 104),
          select(CMD.wPageSize, "Size", "pageSize", [
            { value: "A4", label: "A4" },
            { value: "Letter", label: "Letter" }
          ], 84)
        ]
      }
    ]
  },
  {
    id: "view",
    label: "View",
    groups: [
      {
        label: "Views",
        controls: [
          toggle(CMD.wPrintLayout, "Print Layout", "▤", "printLayout"),
          toggle(CMD.wWebLayout, "Web Layout", "🌐", "webLayout"),
          toggle(CMD.wRuler, "Ruler", "📏", "ruler")
        ]
      },
      {
        label: "Zoom",
        controls: [
          btn(CMD.zoomOut, "Zoom Out", "−"),
          btn(CMD.zoomReset, "100%", "100%"),
          btn(CMD.zoomIn, "Zoom In", "+")
        ]
      }
    ]
  }
];

const EXCEL_TABS: RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        label: "Clipboard",
        controls: [
          btn(CMD.paste, "Paste", "📋", "large"),
          btn(CMD.cut, "Cut", "✂"),
          btn(CMD.copy, "Copy", "⧉"),
          btn(CMD.undo, "Undo", "↶"),
          btn(CMD.redo, "Redo", "↷")
        ]
      },
      {
        label: "Font",
        controls: [
          select(CMD.xFont, "Font", "fontFamily", FONTS, 124),
          select(CMD.xSize, "Size", "fontSize", SIZES, 58),
          toggle(CMD.xBold, "Bold", "B", "bold"),
          toggle(CMD.xItalic, "Italic", "I", "italic"),
          toggle(CMD.xUnderline, "Underline", "U", "underline"),
          color(CMD.xColor, "Font Color", "A", "color"),
          color(CMD.xFill, "Fill Color", "▧", "fill")
        ]
      },
      {
        label: "Alignment",
        controls: [
          toggle(CMD.xLeft, "Left", "≡", "alignLeft"),
          toggle(CMD.xCenter, "Center", "≣", "alignCenter"),
          toggle(CMD.xRight, "Right", "≡", "alignRight")
        ]
      },
      {
        label: "Number",
        controls: [
          btn(CMD.xNumGeneral, "General", "123"),
          btn(CMD.xNumCurrency, "Currency", "$"),
          btn(CMD.xNumPercent, "Percent", "%"),
          btn(CMD.xNumDate, "Date", "📅")
        ]
      },
      {
        label: "Cells",
        controls: [
          btn(CMD.xInsertRow, "Insert Row", "⤒"),
          btn(CMD.xDeleteRow, "Delete Row", "⤓"),
          btn(CMD.xInsertCol, "Insert Col", "⇥"),
          btn(CMD.xDeleteCol, "Delete Col", "⇤"),
          toggle(CMD.xBorders, "Borders", "▣", "border"),
          btn(CMD.xClear, "Clear", "⌫")
        ]
      },
      {
        label: "Editing",
        controls: [btn(CMD.xAutoSum, "AutoSum", "Σ", "large"), btn(CMD.xSortAsc, "Sort A-Z", "A↓"), btn(CMD.xSortDesc, "Sort Z-A", "Z↓")]
      }
    ]
  },
  {
    id: "formulas",
    label: "Formulas",
    groups: [
      {
        label: "Function Library",
        controls: [btn(CMD.xInsertFunction, "Insert Function", "fx", "large")]
      }
    ]
  },
  {
    id: "data",
    label: "Data",
    groups: [
      {
        label: "Sort & Filter",
        controls: [toggle(CMD.xFilter, "Filter", "⏷", "filter")]
      },
      {
        label: "Import / Export",
        controls: [
          btn(CMD.xImport, "Import", "⭳", "large"),
          btn(CMD.xExportXlsx, "Export XLSX", "X", "large"),
          btn(CMD.xExportCsv, "Export CSV", "C", "large")
        ]
      }
    ]
  },
  {
    id: "view",
    label: "View",
    groups: [
      {
        label: "Show",
        controls: [toggle(CMD.xGridlines, "Gridlines", "▦", "gridlines")]
      },
      {
        label: "Window",
        controls: [toggle(CMD.xFreeze, "Freeze Top Row", "❄", "frozen")]
      },
      {
        label: "Zoom",
        controls: [btn(CMD.zoomOut, "Zoom Out", "−"), btn(CMD.zoomReset, "100%", "100%"), btn(CMD.zoomIn, "Zoom In", "+")]
      }
    ]
  }
];

const PP_TABS: RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        label: "Slides",
        controls: [
          btn(CMD.ppNewSlide, "New Slide", "＋", "large"),
          btn(CMD.ppDuplicate, "Duplicate", "⧉"),
          btn(CMD.ppDeleteSlide, "Delete", "🗑")
        ]
      },
      {
        label: "Layout",
        controls: [
          btn(CMD.ppLayoutTitle, "Title Slide", "T", "large"),
          btn(CMD.ppLayoutContent, "Title & Content", "T▤", "large"),
          btn(CMD.ppLayoutBlank, "Blank", "□", "large")
        ]
      },
      {
        label: "Font",
        controls: [
          toggle(CMD.ppBold, "Bold", "B", "bold"),
          toggle(CMD.ppItalic, "Italic", "I", "italic"),
          toggle(CMD.ppUnderline, "Underline", "U", "underline"),
          select(CMD.ppFontSize, "Size", "fontSize", SIZES, 62),
          color(CMD.ppColor, "Font Color", "A", "color")
        ]
      },
      {
        label: "Paragraph",
        controls: [
          toggle(CMD.ppAlignLeft, "Align Left", "≡", "alignLeft"),
          toggle(CMD.ppAlignCenter, "Center", "≣", "alignCenter"),
          toggle(CMD.ppAlignRight, "Align Right", "≡", "alignRight")
        ]
      },
      {
        label: "Arrange",
        controls: [
          btn(CMD.ppFront, "Bring to Front", "⤒"),
          btn(CMD.ppBack, "Send to Back", "⤓"),
          btn(CMD.ppDeleteObject, "Delete", "🗑")
        ]
      }
    ]
  },
  {
    id: "insert",
    label: "Insert",
    groups: [
      {
        label: "Text",
        controls: [btn(CMD.ppTextbox, "Text Box", "T", "large")]
      },
      {
        label: "Shapes",
        controls: [
          btn(CMD.ppRect, "Rectangle", "▭", "large"),
          btn(CMD.ppCircle, "Circle", "◯", "large"),
          btn(CMD.ppTriangle, "Triangle", "△", "large"),
          btn(CMD.ppArrow, "Arrow", "➜", "large"),
          btn(CMD.ppLine, "Line", "／", "large")
        ]
      },
      {
        label: "Images",
        controls: [btn(CMD.ppImage, "Picture", "🖼", "large")]
      }
    ]
  },
  {
    id: "design",
    label: "Design",
    groups: [
      {
        label: "Background",
        controls: [color(CMD.ppBg, "Background", "▧", "bg")]
      },
      {
        label: "Slide Size",
        controls: [btn(CMD.ppRatio169, "16:9", "16:9", "large"), btn(CMD.ppRatio43, "4:3", "4:3", "large")]
      }
    ]
  },
  {
    id: "slideshow",
    label: "Slide Show",
    groups: [
      {
        label: "Start Slide Show",
        controls: [btn(CMD.ppPlayAll, "From Beginning", "▶", "large"), btn(CMD.ppPlayCurrent, "From Current", "▶|", "large")]
      }
    ]
  }
];

export const RIBBON: Record<AppKind, RibbonTab[]> = {
  word: WORD_TABS,
  excel: EXCEL_TABS,
  pp: PP_TABS
};
