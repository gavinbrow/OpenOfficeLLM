// Document tool catalog and dispatcher (P4.22).
//
// Tools execute in the PANE, not the host service. Office.js only exists inside
// the task pane's webview, so the host has no way to touch the document — the
// agent loop therefore runs here: the host streams a tool_call back, the pane
// executes it, and the pane re-sends the conversation with the result appended.
//
// Write tools do not apply anything themselves. They hand an Edit to the mode
// dispatcher, which decides whether to apply it now (direct/agentic) or stage it
// for review (propose). Keeping that decision in one place is what makes the
// mode toggle mean something.

import type {
  CellFormula,
  CellValue,
  DetectedHost,
  DocumentAnchor,
  Edit,
  ShapeGeometry,
  SlideBackgroundFill,
  SlideTextFormatting,
  SlideTextTarget,
  TextAlignment,
  TextTarget,
  ToolDefinition,
} from '@openofficellm/shared'
import {
  getAttachmentBytes,
  uploadAttachment,
  type ToolExecContext,
  type ToolOutcome,
} from '@openofficellm/ui'
import {
  FORMATTING_KEYS,
  normalizeFormatting,
  resolveAlignment,
  hasAnyFormatting,
} from './wordFormat'
import {
  GEOMETRIC_SHAPE_NAMES,
  SLIDE_FORMATTING_KEYS,
  hasAnySlideFormatting,
  normalizeSlideFormatting,
  resolveColor,
  resolveGeometricShape,
  resolveSlideLayout,
} from './powerpointFormat'
import { POWERPOINT_TOOL_REQUIREMENTS, supportsPowerPointApi } from './powerpoint'

/** The dispatcher's context, defined by the UI package so the same shape
 *  serves every shell. Aliased here because the tool bodies below refer to it
 *  by the shorter name throughout. */
export type ToolContext = ToolExecContext

/**
 * Targeting parameters shared by every tool that acts on existing text.
 *
 * One vocabulary across the tools, rather than each one inventing its own, is
 * what makes this learnable in a single pass: a model that works out how to
 * point `format_text` at paragraph 4 can point `insert_hyperlink` there too.
 * Everything is optional and the fallback is the user's selection, which is
 * both the safest default and the one the user is looking at.
 */
const TARGET_PARAMS: Record<string, unknown> = {
  paragraph: { type: 'number', description: 'Zero-based paragraph number to act on.' },
  paragraphs: {
    type: 'array',
    items: { type: 'number' },
    description: 'Several paragraph numbers.',
  },
  from: { type: 'number', description: 'First paragraph of an inclusive range.' },
  to: { type: 'number', description: 'Last paragraph of an inclusive range.' },
  find: {
    type: 'string',
    description:
      'Act on every occurrence of this text instead of a whole paragraph. The only way to reach a phrase inside a paragraph.',
  },
  matchCase: { type: 'boolean', description: 'With find: match case. Default false.' },
  wholeWord: { type: 'boolean', description: 'With find: whole words only. Default false.' },
  firstOnly: { type: 'boolean', description: 'With find: only the first occurrence.' },
  scope: {
    type: 'string',
    enum: ['selection', 'document'],
    description: 'Act on the selection (default) or the entire document.',
  },
}

/** Character and paragraph properties, flat so they can be set in one call. */
const FORMAT_PARAMS: Record<string, unknown> = {
  bold: { type: 'boolean' },
  italic: { type: 'boolean' },
  underline: {
    type: ['boolean', 'string'],
    description: 'true, or a style: single, double, thick, dotted, dash, wave.',
  },
  strikeThrough: { type: 'boolean' },
  doubleStrikeThrough: { type: 'boolean' },
  superscript: { type: 'boolean' },
  subscript: { type: 'boolean' },
  smallCaps: { type: 'boolean' },
  allCaps: { type: 'boolean' },
  color: { type: 'string', description: 'Text colour as #RRGGBB, e.g. #C00000.' },
  highlightColor: {
    type: ['string', 'null'],
    description: 'Highlight as #RRGGBB, or null to remove the highlight.',
  },
  size: { type: 'number', description: 'Font size in points.' },
  font: { type: 'string', description: 'Font family, e.g. "Calibri".' },
  style: {
    type: 'string',
    description:
      'Word style: Heading 1–9, Title, Subtitle, Quote, Intense Quote, List Paragraph, No Spacing, Caption, Strong, Emphasis, Normal, or a custom style name.',
  },
  alignment: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
  lineSpacing: { type: 'number', description: 'Points between lines (24 ≈ double for 12pt).' },
  spaceBefore: { type: 'number', description: 'Points of space above the paragraph.' },
  spaceAfter: { type: 'number', description: 'Points of space below the paragraph.' },
  leftIndent: { type: 'number', description: 'Left indent in points (36 = half an inch).' },
  rightIndent: { type: 'number', description: 'Right indent in points.' },
  firstLineIndent: { type: 'number', description: 'First-line indent in points; negative hangs.' },
  outlineLevel: { type: 'number', description: '1–9 for outline levels, 10 for body text.' },
}

const READ_TOOLS_WORD: ToolDefinition[] = [
  {
    name: 'read_selection',
    description:
      'Read the text the user currently has selected in the document. Returns the full document text if nothing is selected.',
    parameters: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'read_document',
    description:
      'Read the full text of the document, plus its heading outline. Paragraphs are numbered so you can reference them in edits.',
    parameters: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'search_document',
    description:
      'Find paragraphs containing a phrase. Returns paragraph numbers usable with replace_paragraph.',
    parameters: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Text to search for (case-insensitive).' },
      },
      required: ['query'],
    },
  },
  {
    name: 'read_formatting',
    description:
      "Report the font, colour, style, alignment, spacing, and indents currently applied. Use it to match the document's existing look before you change anything, or to check an edit landed.",
    parameters: { type: 'object', properties: { ...TARGET_PARAMS }, required: [] },
  },
]

const WRITE_TOOLS_WORD: ToolDefinition[] = [
  {
    name: 'replace_selection',
    description:
      "Replace the user's current selection with new text. Use this for rewrites of a selected passage.",
    parameters: {
      type: 'object',
      properties: { text: { type: 'string', description: 'The replacement text.' } },
      required: ['text'],
    },
  },
  {
    name: 'insert_text',
    description: 'Insert text before or after the current selection without replacing it.',
    parameters: {
      type: 'object',
      properties: {
        text: { type: 'string', description: 'The text to insert.' },
        position: {
          type: 'string',
          enum: ['before', 'after'],
          description: 'Where to insert relative to the selection. Defaults to after.',
        },
      },
      required: ['text'],
    },
  },
  {
    name: 'replace_paragraph',
    description:
      'Replace one numbered paragraph. Get the number from read_document or search_document first — never guess it.',
    parameters: {
      type: 'object',
      properties: {
        paragraph: { type: 'number', description: 'Zero-based paragraph index.' },
        text: { type: 'string', description: 'The replacement text.' },
      },
      required: ['paragraph', 'text'],
    },
  },
  {
    name: 'add_comment',
    description: 'Attach a review comment to a paragraph without changing its text.',
    parameters: {
      type: 'object',
      properties: {
        paragraph: { type: 'number', description: 'Zero-based paragraph index.' },
        text: { type: 'string', description: 'The comment body.' },
      },
      required: ['paragraph', 'text'],
    },
  },
  {
    name: 'format_text',
    description:
      'Change how text looks: font, size, colour, highlight, bold/italic/underline, style, alignment, spacing, indents. Target the selection (default), paragraph numbers, a paragraph range, the whole document, or every occurrence of a phrase. Only the properties you name change; the rest are left alone.',
    parameters: {
      type: 'object',
      properties: { ...TARGET_PARAMS, ...FORMAT_PARAMS },
      required: [],
    },
  },
  {
    name: 'insert_paragraph',
    description:
      'Add a new paragraph. Use it for headings, new body text, or blank spacing. Paragraph numbers after the insertion point all shift by one, so re-read before further numbered edits.',
    parameters: {
      type: 'object',
      properties: {
        text: { type: 'string', description: 'The paragraph text. Use "" for a blank line.' },
        after: {
          type: ['number', 'string'],
          description:
            'Paragraph number to insert after, or "start", "end", or "selection". Defaults to the end.',
        },
        style: { type: 'string', description: 'Style for the new paragraph, e.g. "Heading 2".' },
      },
      required: ['text'],
    },
  },
  {
    name: 'delete_paragraph',
    description:
      'Delete one paragraph, several, or an inclusive range. Numbers after a deletion shift, so re-read before further numbered edits.',
    parameters: {
      type: 'object',
      properties: {
        paragraph: { type: 'number', description: 'A single paragraph number.' },
        paragraphs: { type: 'array', items: { type: 'number' }, description: 'Several numbers.' },
        from: { type: 'number', description: 'First paragraph of a range.' },
        to: { type: 'number', description: 'Last paragraph of a range.' },
      },
      required: [],
    },
  },
  {
    name: 'set_list',
    description:
      'Turn paragraphs into a bulleted or numbered list, or strip list formatting off them. The paragraphs need not be adjacent.',
    parameters: {
      type: 'object',
      properties: {
        paragraph: { type: 'number', description: 'A single paragraph number.' },
        paragraphs: {
          type: 'array',
          items: { type: 'number' },
          description: 'Paragraph numbers, e.g. [2, 4].',
        },
        from: { type: 'number', description: 'First paragraph of a contiguous range.' },
        to: { type: 'number', description: 'Last paragraph of a contiguous range.' },
        type: {
          type: 'string',
          enum: ['bullet', 'number', 'none'],
          description: '"none" removes list formatting.',
        },
        level: { type: 'number', description: 'Nesting level, 1 = top. Defaults to 1.' },
      },
      required: ['type'],
    },
  },
  {
    name: 'insert_table',
    description:
      'Insert a table. Pass rows as an array of arrays of cell text; the first row is treated as the header unless headerRow is false.',
    parameters: {
      type: 'object',
      properties: {
        rows: {
          type: 'array',
          description: 'Rows of cell text, e.g. [["Region","Revenue"],["North","1200"]].',
          items: { type: 'array', items: { type: 'string' } },
        },
        headerRow: {
          type: 'boolean',
          description: 'Treat the first row as a header. Default true.',
        },
        style: {
          type: 'string',
          description:
            'Table style, e.g. "Table Grid", "Grid Table 4 Accent 1", "List Table 3". Defaults to Grid Table 4 Accent 1.',
        },
        after: {
          type: ['number', 'string'],
          description: 'Paragraph number to insert after, or "start", "end", "selection".',
        },
      },
      required: ['rows'],
    },
  },
  {
    name: 'insert_break',
    description: 'Insert a page break, line break, or section break.',
    parameters: {
      type: 'object',
      properties: {
        type: { type: 'string', enum: ['page', 'line', 'section', 'sectionContinuous'] },
        after: {
          type: ['number', 'string'],
          description: 'Paragraph number to insert after, or "start", "end", "selection".',
        },
      },
      required: ['type'],
    },
  },
  {
    name: 'insert_hyperlink',
    description:
      'Turn existing text into a link. Target the selection, a paragraph, or every occurrence of a phrase.',
    parameters: {
      type: 'object',
      properties: {
        url: { type: 'string', description: 'http(s):// or mailto: address.' },
        text: { type: 'string', description: 'Optional replacement text for the link.' },
        ...TARGET_PARAMS,
      },
      required: ['url'],
    },
  },
  {
    name: 'replace_all',
    description:
      'Find and replace text throughout the document. Reports how many occurrences changed.',
    parameters: {
      type: 'object',
      properties: {
        find: { type: 'string', description: 'Text to find.' },
        replace: { type: 'string', description: 'Replacement text. Use "" to delete.' },
        matchCase: { type: 'boolean' },
        wholeWord: { type: 'boolean' },
      },
      required: ['find', 'replace'],
    },
  },
  {
    name: 'set_header_footer',
    description:
      'Set the page header or footer text, optionally with an automatic page number. Replaces whatever is there now.',
    parameters: {
      type: 'object',
      properties: {
        part: { type: 'string', enum: ['header', 'footer'] },
        text: { type: 'string', description: 'The text. Use "" for a page number alone.' },
        alignment: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
        pageNumber: { type: 'boolean', description: 'Append an automatic page number field.' },
      },
      required: ['part', 'text'],
    },
  },
  {
    name: 'set_page_setup',
    description:
      'Set page orientation, paper size, and margins for the document. Margins are in inches.',
    parameters: {
      type: 'object',
      properties: {
        orientation: { type: 'string', enum: ['portrait', 'landscape'] },
        pageSize: { type: 'string', enum: ['letter', 'legal', 'tabloid', 'a3', 'a4', 'a5'] },
        margins: { type: 'number', description: 'Same margin on all four edges, in inches.' },
        marginTop: { type: 'number' },
        marginBottom: { type: 'number' },
        marginLeft: { type: 'number' },
        marginRight: { type: 'number' },
      },
      required: [],
    },
  },
]

const READ_TOOLS_EXCEL: ToolDefinition[] = [
  {
    name: 'read_range',
    description:
      "Read the selected range, or the sheet's used range if the selection is a single cell. Large ranges are sampled — the true row count is reported.",
    parameters: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'read_sheet',
    description: 'Read the active sheet: structure, column types, and sampled rows.',
    parameters: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'search_document',
    description: 'Find cells on the active sheet containing a value. Returns cell addresses.',
    parameters: {
      type: 'object',
      properties: { query: { type: 'string', description: 'Text to search for.' } },
      required: ['query'],
    },
  },
]

const WRITE_TOOLS_EXCEL: ToolDefinition[] = [
  {
    name: 'write_range',
    description: 'Write literal values into specific cells.',
    parameters: {
      type: 'object',
      properties: {
        sheet: { type: 'string', description: 'Sheet name. Omit for the active sheet.' },
        cells: {
          type: 'array',
          description: 'Cells to write.',
          items: {
            type: 'object',
            properties: {
              cell: { type: 'string', description: 'Address such as B7.' },
              value: { type: ['string', 'number', 'boolean', 'null'] },
            },
            required: ['cell', 'value'],
          },
        },
      },
      required: ['cells'],
    },
  },
  {
    name: 'write_formula',
    description:
      'Write formulas into cells. Refused if the target already holds a formula, so read first when overwriting is intended.',
    parameters: {
      type: 'object',
      properties: {
        sheet: { type: 'string', description: 'Sheet name. Omit for the active sheet.' },
        cells: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              cell: { type: 'string', description: 'Address such as D2.' },
              formula: { type: 'string', description: 'Formula including the leading =.' },
            },
            required: ['cell', 'formula'],
          },
        },
      },
      required: ['cells'],
    },
  },
  {
    name: 'format_range',
    description: 'Apply font, fill, or number formatting to a cell range.',
    parameters: {
      type: 'object',
      properties: {
        range: { type: 'string', description: 'Address such as A1:D10.' },
        bold: { type: 'boolean' },
        italic: { type: 'boolean' },
        color: { type: 'string', description: 'Font colour as hex.' },
        fill: { type: 'string', description: 'Background colour as hex.' },
        numberFormat: { type: 'string', description: 'Number format, e.g. "0.00%".' },
      },
      required: ['range'],
    },
  },
]

// ─── PowerPoint ──────────────────────────────────────────────────────────

/** Where a slide text operation points. The shared targeting vocabulary, in
 *  PowerPoint's terms: a slide, a shape on it, a phrase anywhere in the deck, or
 *  whatever is selected. */
const SLIDE_TARGET_PARAMS: Record<string, unknown> = {
  slide: {
    type: 'number',
    description: 'Zero-based slide number. Get it from read_slide or read_presentation.',
  },
  shape: {
    type: 'number',
    description: 'Zero-based shape number on that slide, as printed by the read tools.',
  },
  find: {
    type: 'string',
    description:
      'Act on every occurrence of this text anywhere in the deck instead of a whole shape.',
  },
  matchCase: { type: 'boolean', description: 'With find: match case. Default false.' },
  wholeWord: { type: 'boolean', description: 'With find: whole words only. Default false.' },
  firstOnly: { type: 'boolean', description: 'With find: only the first occurrence.' },
}

/** Slide text properties PowerPoint can actually set. */
const SLIDE_FORMAT_PARAMS: Record<string, unknown> = {
  bold: { type: 'boolean' },
  italic: { type: 'boolean' },
  underline: { type: 'boolean', description: 'PowerPoint has a single underline style.' },
  strikeThrough: { type: 'boolean' },
  superscript: { type: 'boolean' },
  subscript: { type: 'boolean' },
  allCaps: { type: 'boolean' },
  color: { type: 'string', description: 'Text colour as #RRGGBB, e.g. #C00000.' },
  size: { type: 'number', description: 'Font size in points.' },
  fontName: { type: 'string', description: 'Font family, e.g. "Calibri".' },
  alignment: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
  bullet: { type: 'boolean', description: 'true adds bullets, false removes them.' },
  level: { type: 'number', description: 'Outline indent level, 0–8.' },
}

const GEOMETRY_PARAMS: Record<string, unknown> = {
  left: { type: 'number', description: 'Inches from the left edge of the slide.' },
  top: { type: 'number', description: 'Inches from the top edge of the slide.' },
  width: { type: 'number', description: 'Width in inches.' },
  height: { type: 'number', description: 'Height in inches.' },
}

const READ_TOOLS_POWERPOINT: ToolDefinition[] = [
  {
    name: 'read_selection',
    description:
      'Read the text the user currently has selected in PowerPoint. If nothing is selected, reads the slide the user is on.',
    parameters: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'read_slide',
    description:
      "Read the current slide: its title, every shape's text, and any tables. Shape numbers are zero-based and are what the edit tools expect back.",
    parameters: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'read_presentation',
    description:
      'Read the whole deck, slide by slide, numbered from 0, plus the slide-title outline. Long decks are truncated — read individual slides or search for the rest.',
    parameters: { type: 'object', properties: {}, required: [] },
  },
  {
    name: 'read_image',
    description:
      'Render a slide, or one shape on it, to a PNG image and attach it so you can see it. Use it to look at pictures, charts, diagrams, colours and layout, which read_slide cannot show (it returns text only). Defaults to the slide the user is viewing.',
    parameters: {
      type: 'object',
      properties: {
        slide: {
          type: 'number',
          description: 'Zero-based slide number. Omit for the slide the user is viewing.',
        },
        shape: {
          type: 'number',
          description:
            'Zero-based shape number on that slide, as read_slide prints it. Needs "slide".',
        },
      },
      required: [],
    },
  },
  {
    name: 'search_document',
    description:
      'Find text anywhere in the deck. Returns locations such as "slide 3, shape 2", and table cells as "slide 3, shape 2 (cell 1,2)".',
    parameters: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Text to search for (case-insensitive).' },
      },
      required: ['query'],
    },
  },
  {
    name: 'read_formatting',
    description:
      "Report the font, colour, size, alignment, bullet and indent level currently applied. Target the selection, a slide, or one shape. Use it to match the deck's existing look or to check an edit landed.",
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        shape: SLIDE_TARGET_PARAMS.shape,
        find: {
          type: 'string',
          description: 'Report the first text frame containing this phrase.',
        },
      },
      required: [],
    },
  },
]

const WRITE_TOOLS_POWERPOINT: ToolDefinition[] = [
  {
    name: 'set_shape_text',
    description:
      'Replace all the text in one shape (a text box or placeholder). Get slide and shape numbers from read_slide first — never guess them.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        shape: SLIDE_TARGET_PARAMS.shape,
        text: { type: 'string', description: 'The replacement text.' },
      },
      required: ['slide', 'shape', 'text'],
    },
  },
  {
    name: 'set_table_cell_text',
    description:
      'Replace the text in one cell of a table shape. Row and column numbers are zero-based, as read_slide prints them. Merged-away cells cannot be written; edit the top-left cell of the merged area.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        shape: SLIDE_TARGET_PARAMS.shape,
        row: { type: 'number', description: 'Zero-based row index within the table.' },
        col: { type: 'number', description: 'Zero-based column index within the table.' },
        text: { type: 'string', description: 'The cell text.' },
      },
      required: ['slide', 'shape', 'row', 'col', 'text'],
    },
  },
  {
    name: 'add_slide',
    description:
      'Append a new slide at the end of the deck, optionally using a named built-in layout and filling its title and body placeholders. A new slide is always appended; use move_slide afterwards to put it where you want it.',
    parameters: {
      type: 'object',
      properties: {
        layout: {
          type: 'string',
          enum: [
            'titleSlide',
            'titleAndContent',
            'sectionHeader',
            'twoContent',
            'comparison',
            'titleOnly',
            'blank',
            'contentWithCaption',
            'pictureWithCaption',
          ],
          description: 'Built-in layout name. Defaults to the deck default.',
        },
        title: { type: 'string', description: 'Text for the title placeholder.' },
        body: { type: 'string', description: 'Text for the body/content placeholder.' },
      },
      required: [],
    },
  },
  {
    name: 'delete_slides',
    description:
      'Delete one or more slides. Slide numbers after a deletion shift, so re-read before further numbered edits.',
    parameters: {
      type: 'object',
      properties: {
        slide: { type: 'number', description: 'A single zero-based slide number.' },
        slides: {
          type: 'array',
          items: { type: 'number' },
          description: 'Several slide numbers, e.g. [2, 5].',
        },
      },
      required: [],
    },
  },
  {
    name: 'duplicate_slide',
    description:
      'Duplicate a slide and place the copy directly after it, keeping its formatting. Slides after it shift down one.',
    parameters: {
      type: 'object',
      properties: { slide: SLIDE_TARGET_PARAMS.slide },
      required: ['slide'],
    },
  },
  {
    name: 'move_slide',
    description:
      'Move a slide to a new position in the deck. Both numbers are zero-based; "to" is the FINAL position (0 = first). Later slides shift to close the gap, so re-read before further numbered edits.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        to: { type: 'number', description: 'Final zero-based position for the slide.' },
      },
      required: ['slide', 'to'],
    },
  },
  {
    name: 'set_slide_size',
    description:
      'Set the deck-wide slide size in inches, e.g. 13.333 × 7.5 for widescreen or 10 × 7.5 for 4:3. Valid range is 1–56 inches each way.',
    parameters: {
      type: 'object',
      properties: {
        width: { type: 'number', description: 'Slide width in inches.' },
        height: { type: 'number', description: 'Slide height in inches.' },
      },
      required: ['width', 'height'],
    },
  },
  {
    name: 'add_text_box',
    description: 'Add a text box to a slide at an optional position and size in inches.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        text: { type: 'string', description: 'The text content.' },
        ...GEOMETRY_PARAMS,
      },
      required: ['slide', 'text'],
    },
  },
  {
    name: 'add_shape',
    description:
      'Add a geometric shape or line to a slide, optionally with text, a fill colour, and a line colour and weight.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        shapeType: {
          type: 'string',
          enum: [...GEOMETRIC_SHAPE_NAMES],
          description: 'Which shape to draw.',
        },
        text: { type: 'string', description: 'Text to put inside the shape.' },
        fillColor: { type: 'string', description: 'Fill as #RRGGBB.' },
        lineColor: { type: 'string', description: 'Outline as #RRGGBB.' },
        lineWidth: { type: 'number', description: 'Outline weight in points.' },
        ...GEOMETRY_PARAMS,
      },
      required: ['slide', 'shapeType'],
    },
  },
  {
    name: 'add_image',
    description:
      'Add a picture to a slide. The picture comes either from base64 image data or from an image a tool attached earlier (a rendered slide, a generated chart or molecule), by its attachment id. Office.js has no native add-picture API, so this creates a picture-filled rectangle; cropping and compression are not available.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        data: {
          type: 'string',
          description:
            'Base64 image bytes, without a data: prefix. Leave out when using attachmentId.',
        },
        attachmentId: {
          type: 'string',
          description:
            "Id of an image attached by an earlier tool result (read_image, or an MCP chart/molecule tool). The id appears in that result's attached-image note. Use instead of data.",
        },
        mimeType: { type: 'string', description: 'Image MIME type. Defaults to image/png.' },
        altText: { type: 'string', description: 'Accessibility description for the picture.' },
        ...GEOMETRY_PARAMS,
      },
      required: ['slide'],
    },
  },
  {
    name: 'add_table',
    description:
      'Add a table to a slide. Pass rows as an array of arrays of cell text; the first row is highlighted as a header unless headerRow is false.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        rows: {
          type: 'array',
          description: 'Rows of cell text, e.g. [["Region","Revenue"],["North","1200"]].',
          items: { type: 'array', items: { type: 'string' } },
        },
        headerRow: { type: 'boolean', description: 'Highlight the first row. Default true.' },
        ...GEOMETRY_PARAMS,
      },
      required: ['slide', 'rows'],
    },
  },
  {
    name: 'format_slide_text',
    description:
      'Change how slide text looks: font, size, colour, bold/italic/underline, capitals, alignment, bullets and indent level. Target the selection (default), a whole slide, one shape, or every occurrence of a phrase. Only the properties you name change. PowerPoint has no paragraph spacing or indent API, so those arguments are reported as unsupported rather than ignored.',
    parameters: {
      type: 'object',
      properties: { ...SLIDE_TARGET_PARAMS, ...SLIDE_FORMAT_PARAMS },
      required: [],
    },
  },
  {
    name: 'delete_shape',
    description: 'Delete one shape from a slide.',
    parameters: {
      type: 'object',
      properties: { slide: SLIDE_TARGET_PARAMS.slide, shape: SLIDE_TARGET_PARAMS.shape },
      required: ['slide', 'shape'],
    },
  },
  {
    name: 'set_slide_background',
    description:
      'Set a slide background: solid colour, gradient, pattern, or a picture from base64 data. Office.js can choose a linear gradient type but cannot set its stops or angle, so a gradient keeps the theme colours.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        type: { type: 'string', enum: ['solid', 'gradient', 'pattern', 'picture'] },
        color: { type: 'string', description: 'Solid fill colour as #RRGGBB.' },
        pattern: { type: 'string', description: 'Pattern name, e.g. percent50 or diagonalBrick.' },
        foregroundColor: { type: 'string', description: 'Pattern foreground as #RRGGBB.' },
        backgroundColor: { type: 'string', description: 'Pattern background as #RRGGBB.' },
        image: { type: 'string', description: 'Base64 image data for a picture background.' },
        imageMimeType: { type: 'string', description: 'MIME type of the background image.' },
      },
      required: ['slide', 'type'],
    },
  },
  {
    name: 'set_alt_text',
    description:
      'Set the accessibility description (and optionally a title) on a shape or picture.',
    parameters: {
      type: 'object',
      properties: {
        slide: SLIDE_TARGET_PARAMS.slide,
        shape: SLIDE_TARGET_PARAMS.shape,
        altText: { type: 'string', description: 'The description screen readers announce.' },
        title: { type: 'string', description: 'Optional short alt-text title.' },
      },
      required: ['slide', 'shape', 'altText'],
    },
  },
  {
    name: 'add_slide_hyperlink',
    description:
      'Turn slide text into a link. Target the selection, a slide, a shape, or every occurrence of a phrase. Table text cannot be linked through Office.js.',
    parameters: {
      type: 'object',
      properties: {
        url: { type: 'string', description: 'http(s):// or mailto: address.' },
        text: { type: 'string', description: 'Optional replacement label for the link.' },
        ...SLIDE_TARGET_PARAMS,
      },
      required: ['url'],
    },
  },
  {
    name: 'replace_all',
    description:
      'Find and replace text throughout the deck, including table cells. Reports how many occurrences changed. Run-level formatting inside a multi-run paragraph collapses to the first run.',
    parameters: {
      type: 'object',
      properties: {
        find: { type: 'string', description: 'Text to find.' },
        replace: { type: 'string', description: 'Replacement text. Use "" to delete.' },
        matchCase: { type: 'boolean' },
        wholeWord: { type: 'boolean' },
      },
      required: ['find', 'replace'],
    },
  },
]

/**
 * The tool catalog for a host.
 *
 * Write tools are withheld entirely when the context scope is 'none' — the user
 * has said the model may not see the document, and a model that can rewrite what
 * it cannot read is strictly worse than one that can do neither.
 */
export function toolCatalog(host: DetectedHost, allowWrites: boolean): ToolDefinition[] {
  // 'browser' cannot reach this shell — the Office pane only ever detects Word,
  // Excel or PowerPoint — but the Shell contract is shared, so the signature
  // admits it and the answer is the same as for 'none': no tools rather than
  // Word's tools pointed at something that is not a Word document.
  if (host !== 'word' && host !== 'excel' && host !== 'powerpoint') return []
  if (host === 'powerpoint') {
    // Old Office builds get a reduced pack rather than tools that fail when
    // called. The requirement for each tool lives beside the adapter that
    // enforces it, so the catalog and the guards cannot drift apart. Reads are
    // filtered too: read_image cannot render on a build that lacks the API.
    const supported = (tool: ToolDefinition) => {
      const needs = POWERPOINT_TOOL_REQUIREMENTS[tool.name]
      return !needs || supportsPowerPointApi(needs)
    }
    const read = READ_TOOLS_POWERPOINT.filter(supported)
    const write = WRITE_TOOLS_POWERPOINT.filter(supported)
    return allowWrites ? [...read, ...write] : [...read]
  }
  const read = host === 'word' ? READ_TOOLS_WORD : READ_TOOLS_EXCEL
  const write = host === 'word' ? WRITE_TOOLS_WORD : WRITE_TOOLS_EXCEL
  return allowWrites ? [...read, ...write] : [...read]
}

const WRITE_TOOL_NAMES = new Set([
  ...WRITE_TOOLS_WORD.map((t) => t.name),
  ...WRITE_TOOLS_EXCEL.map((t) => t.name),
  ...WRITE_TOOLS_POWERPOINT.map((t) => t.name),
  // No longer advertised, but still dispatched — see `format_paragraph` below.
  'format_paragraph',
])

export function isWriteTool(name: string): boolean {
  return WRITE_TOOL_NAMES.has(name)
}

/** Argument names that say *where* to act, so they are never mistaken for
 *  formatting properties when the rest of the bag is handed to the formatter. */
const TARGET_KEYS = new Set([
  'paragraph',
  'paragraphs',
  'from',
  'to',
  'find',
  'query',
  'search',
  'matchCase',
  'wholeWord',
  'firstOnly',
  'scope',
  'target',
])

/** Models fill unused parameters with explicit nulls rather than omitting them,
 *  and `null` coerces to 0 — so "no paragraph given" would silently become
 *  "paragraph 0" unless absence is checked for properly. */
function given(v: unknown): boolean {
  return v !== undefined && v !== null && v !== ''
}

function asIndexList(v: unknown): number[] | null {
  const list = (Array.isArray(v) ? v : [v]).filter(given)
  const out: number[] = []
  for (const item of list) {
    const n = typeof item === 'number' ? item : Number(item)
    if (!Number.isInteger(n) || n < 0) return null
    out.push(n)
  }
  return out.length > 0 ? out : null
}

/**
 * A `from`/`to` range is expanded into a list before the host ever sees it, so
 * a hallucinated `to: 100000000` allocates a hundred-million-element array and
 * freezes the pane. Real requests span a handful of paragraphs; this ceiling is
 * far above any legitimate batch while keeping the allocation bounded.
 */
const MAX_PARAGRAPH_RANGE = 1_000

/**
 * Work out what the model wants to act on.
 *
 * Order matters: an explicit phrase beats paragraph numbers, numbers beat the
 * scope keyword, and the selection is the fallback. Models routinely send both
 * `find` and a paragraph number when they mean "this phrase, which is in that
 * paragraph" — honouring the phrase is what they meant.
 */
function parseTarget(args: Record<string, unknown>): TextTarget | { error: string } {
  const find = args.find ?? args.query ?? args.search
  if (typeof find === 'string' && find.trim()) {
    return {
      kind: 'search',
      search: find,
      matchCase: args.matchCase === true,
      wholeWord: args.wholeWord === true,
      firstOnly: args.firstOnly === true,
    }
  }

  if (given(args.paragraphs) || given(args.paragraph)) {
    const indices = asIndexList(given(args.paragraphs) ? args.paragraphs : args.paragraph)
    if (!indices) return { error: 'Paragraph numbers must be whole numbers, zero or greater.' }
    return { kind: 'paragraphs', paragraphs: indices }
  }

  if (given(args.from) || given(args.to)) {
    const from = Number(given(args.from) ? args.from : args.to)
    const to = Number(given(args.to) ? args.to : args.from)
    if (!Number.isInteger(from) || !Number.isInteger(to) || from < 0 || to < 0) {
      return { error: '"from" and "to" must be whole paragraph numbers.' }
    }
    const lo = Math.min(from, to)
    const hi = Math.max(from, to)
    const count = hi - lo + 1
    // Bound before allocating: `Array.from({ length: count })` with a
    // hallucinated upper bound is what freezes the pane.
    if (count > MAX_PARAGRAPH_RANGE) {
      return {
        error: `Paragraph range ${lo}–${hi} covers ${count} paragraphs; at most ${MAX_PARAGRAPH_RANGE} can be targeted at once. Use a smaller range.`,
      }
    }
    return {
      kind: 'paragraphs',
      paragraphs: Array.from({ length: count }, (_, i) => lo + i),
    }
  }

  // `target` is as natural a name as `scope`; accepting only one of them would
  // silently fall back to the selection when the model picked the other.
  const named = args.scope ?? args.target
  const scope = typeof named === 'string' ? named.trim().toLowerCase() : ''
  if (scope === 'document' || scope === 'all' || scope === 'body') return { kind: 'document' }
  if (scope && scope !== 'selection') {
    return { error: `Unknown scope "${String(args.scope)}". Use "selection" or "document".` }
  }
  return { kind: 'selection' }
}

/** Where an insertion goes. Defaults to the end of the document, which is the
 *  only choice that cannot silently overwrite or interleave with existing text. */
function parseAnchor(v: unknown): DocumentAnchor | { error: string } {
  if (v === undefined || v === null || v === '') return 'end'
  if (typeof v === 'number' || (typeof v === 'string' && /^\d+$/.test(v.trim()))) {
    const n = Number(v)
    if (!Number.isInteger(n) || n < 0) return { error: 'Paragraph numbers start at 0.' }
    return n
  }
  const word = String(v).trim().toLowerCase()
  if (word === 'start' || word === 'beginning' || word === 'top') return 'start'
  if (word === 'end' || word === 'bottom' || word === 'append') return 'end'
  if (word === 'selection' || word === 'cursor' || word === 'here') return 'selection'
  return {
    error: `Unknown position "${String(v)}". Use a paragraph number, "start", "end", or "selection".`,
  }
}

/**
 * Coerce whatever shape a model produced into a grid of cell text.
 *
 * Asked for a table of data, models emit an array of objects about as often as
 * an array of arrays. Rejecting that costs a round trip to say something the
 * caller could have worked out, so objects are turned into a header row plus
 * value rows using the keys of the first object.
 */
const PAGE_SIZES = ['letter', 'legal', 'tabloid', 'a3', 'a4', 'a5'] as const

/** Paragraph numbers for tools that act on paragraphs as whole units. Reuses
 *  the shared targeting vocabulary so `paragraphs: [2, 4]` and `from`/`to` both
 *  work, and refuses the phrase form, which cannot address a whole paragraph. */
function paragraphNumbers(
  args: Record<string, unknown>,
  tool: string,
): { list: number[] } | { error: string } {
  const target = parseTarget(args)
  if ('error' in target) return target
  if (target.kind !== 'paragraphs' || !target.paragraphs?.length) {
    return {
      error: `${tool} needs paragraph numbers: "paragraph", "paragraphs", or "from" and "to".`,
    }
  }
  return { list: target.paragraphs }
}

/** Phrasing for the proposal card and the tool result, so the user reads
 *  "Format 3 paragraphs" rather than a serialized target object. A bare noun
 *  phrase, so callers can put their own verb in front of it. */
function describeTarget(target: TextTarget): string {
  switch (target.kind) {
    case 'document':
      return 'the whole document'
    case 'search':
      return `${target.firstOnly ? 'the first' : 'every'} "${target.search}"`
    case 'paragraphs': {
      const list = target.paragraphs ?? []
      if (list.length === 1) return `paragraph ${list[0]}`
      if (list.length <= 4) return `paragraphs ${list.join(', ')}`
      return `${list.length} paragraphs`
    }
    default:
      return 'the selection'
  }
}

function describeAnchor(at: DocumentAnchor): string {
  if (at === 'start') return 'at the start'
  if (at === 'end') return 'at the end'
  if (at === 'selection') return 'at the cursor'
  return `after paragraph ${at}`
}

function normalizeTableRows(raw: unknown): string[][] | null {
  if (!Array.isArray(raw) || raw.length === 0) return null

  const first = raw[0]
  if (first && typeof first === 'object' && !Array.isArray(first)) {
    const columns = Object.keys(first as Record<string, unknown>)
    if (columns.length === 0) return null
    const body = raw.map((row) => {
      const record = (row ?? {}) as Record<string, unknown>
      return columns.map((c) => String(record[c] ?? ''))
    })
    return [columns, ...body]
  }

  const rows = raw.map((row) =>
    Array.isArray(row) ? row.map((cell) => String(cell ?? '')) : [String(row ?? '')],
  )
  return rows.length > 0 ? rows : null
}

// ─── PowerPoint argument parsing ─────────────────────────────────────────

function slideNumberArg(
  args: Record<string, unknown>,
  key = 'slide',
): { value: number } | { error: string } {
  if (!given(args[key])) {
    return { error: `A zero-based "${key}" number is required.` }
  }
  const n = typeof args[key] === 'number' ? (args[key] as number) : Number(args[key])
  if (!Number.isInteger(n) || n < 0) {
    return { error: `"${key}" must be a whole number, zero or greater.` }
  }
  return { value: n }
}

function shapeNumberArg(args: Record<string, unknown>): { value: number } | { error: string } {
  return slideNumberArg(args, 'shape')
}

/** Work out what a slide text operation applies to. A phrase beats a shape
 *  number, which beats a slide number, which falls back to the selection — the
 *  same precedence as the Word targeting vocabulary, for the same reasons. */
function parseSlideTarget(args: Record<string, unknown>): SlideTextTarget | { error: string } {
  const find = args.find ?? args.query ?? args.search
  if (typeof find === 'string' && find.trim()) {
    return {
      kind: 'search',
      search: find,
      matchCase: args.matchCase === true,
      wholeWord: args.wholeWord === true,
      firstOnly: args.firstOnly === true,
    }
  }
  if (given(args.slide) && given(args.shape)) {
    const slide = slideNumberArg(args)
    if ('error' in slide) return slide
    const shape = shapeNumberArg(args)
    if ('error' in shape) return shape
    return { kind: 'shape', slide: slide.value, shape: shape.value }
  }
  if (given(args.slide)) {
    const slide = slideNumberArg(args)
    if ('error' in slide) return slide
    return { kind: 'slide', slide: slide.value }
  }
  if (given(args.shape)) {
    return { error: 'A shape number needs its slide: pass "slide" as well as "shape".' }
  }
  return { kind: 'selection' }
}

function describeSlideTarget(target: SlideTextTarget): string {
  switch (target.kind) {
    case 'slide':
      return `slide ${target.slide}`
    case 'shape':
      return `shape ${target.shape} on slide ${target.slide}`
    case 'search':
      return `${target.firstOnly ? 'the first' : 'every'} "${target.search}"`
    default:
      return 'the selection'
  }
}

/** Where a read_image render points. No slide number is the slide the user is
 *  on, not the selection, so it gets its own wording. */
function describeImageTarget(target: { slide?: number; shape?: number }): string {
  if (target.shape !== undefined) return `shape ${target.shape} on slide ${target.slide}`
  return target.slide === undefined ? 'the current slide' : `slide ${target.slide}`
}

/** The file name a rendered image is uploaded under, so the attachment chip
 *  says what the image is. */
function imageFileName(target: { slide?: number; shape?: number }): string {
  if (target.shape !== undefined) return `slide-${target.slide}-shape-${target.shape}.png`
  return `slide-${target.slide ?? 'current'}.png`
}

/** Decode bare base64 (no `data:` prefix) into the bytes it stands for. */
function base64Bytes(base64: string): Uint8Array<ArrayBuffer> {
  const binary = atob(base64)
  return Uint8Array.from(binary, (char) => char.charCodeAt(0))
}

/** Encode bytes as bare base64 (no `data:` prefix). Built a chunk at a time:
 *  spreading a whole image into String.fromCharCode overflows the call stack. */
function base64FromBytes(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer)
  const CHUNK = 0x8000
  let binary = ''
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK))
  }
  return btoa(binary)
}

function geometryArgs(
  args: Record<string, unknown>,
): ShapeGeometry | undefined | { error: string } {
  const geometry: ShapeGeometry = {}
  let any = false
  for (const key of ['left', 'top', 'width', 'height'] as const) {
    if (!given(args[key])) continue
    const n = typeof args[key] === 'number' ? (args[key] as number) : Number(args[key])
    if (!Number.isFinite(n) || n < 0) {
      return { error: `"${key}" must be a number of inches, zero or greater.` }
    }
    geometry[key] = n
    any = true
  }
  return any ? geometry : undefined
}

/** Turn a format_slide_text argument bag into formatting plus the list of things
 *  the caller should be told were not applied. */
function slideFormattingArgs(args: Record<string, unknown>): {
  formatting: SlideTextFormatting
  problems: string[]
} {
  const raw: Record<string, unknown> = {}
  for (const [key, value] of Object.entries(args)) {
    if (!SLIDE_TARGET_KEYS.has(key)) raw[key] = value
  }
  const { formatting, unknown, invalid } = normalizeSlideFormatting(raw)
  const problems = [...invalid]
  if (unknown.length > 0) {
    problems.push(
      `${unknown.join(', ')} — not a formatting property. Supported: ${SLIDE_FORMATTING_KEYS.join(', ')}`,
    )
  }
  return { formatting, problems }
}

/** Arguments that describe *where* rather than *how*, so they are never handed
 *  to the formatter. */
const SLIDE_TARGET_KEYS = new Set([
  'slide',
  'shape',
  'find',
  'query',
  'search',
  'matchCase',
  'wholeWord',
  'firstOnly',
  'target',
  'scope',
])

function parseArgs(raw: string): Record<string, unknown> {
  try {
    const parsed = JSON.parse(raw || '{}')
    return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : {}
  } catch {
    return {}
  }
}

function requireString(args: Record<string, unknown>, key: string): string | null {
  const v = args[key]
  return typeof v === 'string' && v.length > 0 ? v : null
}

function requireIndex(args: Record<string, unknown>, key: string): number | null {
  const v = args[key]
  const n = typeof v === 'number' ? v : Number(v)
  return Number.isInteger(n) && n >= 0 ? n : null
}

/**
 * Execute one document tool call.
 *
 * Errors come back as tool results, not exceptions: the model can read "no
 * paragraph 40" and correct itself, whereas a thrown error would kill the turn.
 */
export async function executeDocumentTool(
  name: string,
  argsJson: string,
  ctx: ToolContext,
): Promise<ToolOutcome> {
  const args = parseArgs(argsJson)
  const { adapter, mode } = ctx

  try {
    switch (name) {
      // ── Word reads ──
      case 'read_selection': {
        const c = await adapter.getContext('selection')
        return {
          content: c.text
            ? `(${c.scope})\n${c.text}`
            : 'There is nothing to read in the current context.',
          isError: false,
        }
      }
      case 'read_document': {
        const c = await adapter.getContext('document')
        const outline = c.outline ? `Outline:\n${c.outline}\n\n` : ''
        return {
          content: c.text ? `${outline}${c.text}` : 'The document is empty.',
          isError: false,
        }
      }

      // ── Excel reads ──
      case 'read_range': {
        const c = await adapter.getContext('range')
        return { content: c.text || 'The selected range is empty.', isError: false }
      }
      case 'read_sheet': {
        const c = await adapter.getContext('sheet')
        const outline = c.outline ? `${c.outline}\n\n` : ''
        return { content: `${outline}${c.text || 'The sheet is empty.'}`, isError: false }
      }

      // ── PowerPoint reads ──
      case 'read_slide': {
        const c = await adapter.getContext('slide')
        const outline = c.outline ? `Deck outline:\n${c.outline}\n\n` : ''
        return {
          content: c.text ? `${outline}${c.text}` : 'The slide is empty.',
          isError: false,
        }
      }
      case 'read_presentation': {
        const c = await adapter.getContext('presentation')
        const outline = c.outline ? `Outline:\n${c.outline}\n\n` : ''
        return {
          content: c.text ? `${outline}${c.text}` : 'The presentation is empty.',
          isError: false,
        }
      }
      case 'read_image': {
        if (adapter.host !== 'powerpoint' || !adapter.renderImage) {
          return { content: 'read_image is only available in PowerPoint.', isError: true }
        }
        let target: { slide?: number; shape?: number } = {}
        if (given(args.slide)) {
          const slide = slideNumberArg(args)
          if ('error' in slide) return { content: slide.error, isError: true }
          if (given(args.shape)) {
            const shape = shapeNumberArg(args)
            if ('error' in shape) return { content: shape.error, isError: true }
            target = { slide: slide.value, shape: shape.value }
          } else {
            target = { slide: slide.value }
          }
        } else if (given(args.shape)) {
          return {
            content: 'A shape number needs its slide: pass "slide" as well as "shape".',
            isError: true,
          }
        }
        // Caught here rather than by the dispatcher: the adapter's refusals are
        // worded for the model already and need no "tool failed" prefix.
        try {
          const image = await adapter.renderImage(target)
          const file = new File([base64Bytes(image.data)], imageFileName(target), {
            type: image.mimeType,
          })
          const up = await uploadAttachment(file)
          return {
            content: `Attached image ${up.fileName} (id: ${up.id}): a PNG render of ${describeImageTarget(target)}. Look at the image to answer questions about visual content.`,
            isError: false,
            attachments: [
              {
                id: up.id,
                fileName: up.fileName,
                kind: 'image',
                mimeType: up.mimeType,
                tokenEstimate: 0,
              },
            ],
          }
        } catch (e) {
          return { content: (e as Error).message ?? String(e), isError: true }
        }
      }

      // ── Shared ──
      case 'search_document': {
        const query = requireString(args, 'query')
        if (!query) return { content: 'search_document requires a "query".', isError: true }
        const hits = await adapter.search(query)
        if (hits.length === 0) return { content: `No matches for "${query}".`, isError: false }
        return {
          content: hits.map((h) => `[${h.location}] ${h.text}`).join('\n'),
          isError: false,
        }
      }

      // ── Word writes ──
      case 'replace_selection': {
        const text = requireString(args, 'text')
        if (text === null) return { content: 'replace_selection requires "text".', isError: true }
        return stageOrApply(ctx, { kind: 'replaceSelection', text }, 'Replace the selection')
      }
      case 'insert_text': {
        const text = requireString(args, 'text')
        if (text === null) return { content: 'insert_text requires "text".', isError: true }
        const before = String(args.position ?? 'after') === 'before'
        return stageOrApply(
          ctx,
          before ? { kind: 'insertBefore', text } : { kind: 'insertAfter', text },
          `Insert text ${before ? 'before' : 'after'} the selection`,
        )
      }
      case 'replace_paragraph': {
        const idx = requireIndex(args, 'paragraph')
        const text = requireString(args, 'text')
        if (idx === null)
          return { content: 'replace_paragraph needs a "paragraph" index.', isError: true }
        if (text === null) return { content: 'replace_paragraph requires "text".', isError: true }
        return stageOrApply(
          ctx,
          { kind: 'replaceRange', rangeId: String(idx), text },
          `Replace paragraph ${idx}`,
        )
      }
      case 'add_comment': {
        const idx = requireIndex(args, 'paragraph')
        const text = requireString(args, 'text')
        if (idx === null || text === null) {
          return { content: 'add_comment needs "paragraph" and "text".', isError: true }
        }
        return stageOrApply(
          ctx,
          { kind: 'addComment', rangeId: String(idx), text },
          `Comment on paragraph ${idx}`,
        )
      }
      // `format_paragraph` was the whole of Word formatting before format_text.
      // Still dispatched, unadvertised: transcripts persisted by an earlier
      // build replay through here, and models that learned the old name keep
      // working instead of getting "unknown tool".
      case 'format_paragraph':
      case 'format_text': {
        const target = parseTarget(args)
        if ('error' in target) return { content: target.error, isError: true }

        const raw: Record<string, unknown> = {}
        for (const [k, v] of Object.entries(args)) if (!TARGET_KEYS.has(k)) raw[k] = v
        const { formatting, unknown, invalid } = normalizeFormatting(raw)

        const problems = [...invalid]
        if (unknown.length > 0) {
          problems.push(
            `${unknown.join(', ')} — not a formatting property. Supported: ${FORMATTING_KEYS.join(', ')}`,
          )
        }
        if (!hasAnyFormatting(formatting)) {
          return {
            content:
              problems.length > 0
                ? `Nothing was changed. ${problems.join('; ')}.`
                : `format_text needs at least one property to change (${FORMATTING_KEYS.join(', ')}).`,
            isError: true,
          }
        }

        const outcome = await Promise.resolve(
          stageOrApply(
            ctx,
            { kind: 'formatText', target, formatting },
            `Format ${describeTarget(target)}`,
          ),
        )
        // Applying what worked and naming what did not beats refusing the whole
        // call — but reporting only the success would teach the model that an
        // unsupported property is fine.
        return problems.length > 0
          ? {
              content: `${outcome.content}\nNot applied: ${problems.join('; ')}.`,
              isError: outcome.isError,
            }
          : outcome
      }

      case 'insert_paragraph': {
        const text = args.text
        if (typeof text !== 'string') {
          return {
            content: 'insert_paragraph requires "text" (use "" for a blank line).',
            isError: true,
          }
        }
        const at = parseAnchor(args.after ?? args.at ?? args.position)
        if (typeof at === 'object') return { content: at.error, isError: true }
        const style = typeof args.style === 'string' ? args.style : undefined
        return stageOrApply(
          ctx,
          { kind: 'insertParagraph', at, text, style },
          `Insert a paragraph ${describeAnchor(at)}`,
        )
      }

      case 'delete_paragraph': {
        const paragraphs = paragraphNumbers(args, 'delete_paragraph')
        if ('error' in paragraphs) return { content: paragraphs.error, isError: true }
        return stageOrApply(
          ctx,
          { kind: 'deleteParagraphs', paragraphs: paragraphs.list },
          `Delete ${describeTarget({ kind: 'paragraphs', paragraphs: paragraphs.list })}`,
        )
      }

      case 'set_list': {
        const paragraphs = paragraphNumbers(args, 'set_list')
        if ('error' in paragraphs) return { content: paragraphs.error, isError: true }
        const raw = String(args.type ?? args.listType ?? '').toLowerCase()
        const listType =
          raw === 'bullet' || raw === 'bulleted' || raw === 'unordered'
            ? ('bullet' as const)
            : raw === 'number' || raw === 'numbered' || raw === 'ordered'
              ? ('number' as const)
              : raw === 'none' || raw === 'remove'
                ? ('none' as const)
                : null
        if (!listType) {
          return { content: 'set_list "type" must be bullet, number, or none.', isError: true }
        }
        const level = Number(args.level)
        const where = describeTarget({ kind: 'paragraphs', paragraphs: paragraphs.list })
        return stageOrApply(
          ctx,
          {
            kind: 'setList',
            paragraphs: paragraphs.list,
            listType,
            level: Number.isFinite(level) ? level : undefined,
          },
          listType === 'none'
            ? `Remove list formatting from ${where}`
            : `Make ${where} a ${listType === 'bullet' ? 'bulleted' : 'numbered'} list`,
        )
      }

      case 'insert_table': {
        const rows = normalizeTableRows(args.rows ?? args.data ?? args.values)
        if (!rows) {
          return {
            content: 'insert_table needs "rows" as an array of arrays of cell text.',
            isError: true,
          }
        }
        const at = parseAnchor(args.after ?? args.at ?? args.position)
        if (typeof at === 'object') return { content: at.error, isError: true }
        const columns = Math.max(...rows.map((r) => r.length))
        return stageOrApply(
          ctx,
          {
            kind: 'insertTable',
            at,
            rows,
            headerRow: args.headerRow !== false,
            style: typeof args.style === 'string' ? args.style : undefined,
          },
          `Insert a ${rows.length}×${columns} table ${describeAnchor(at)}`,
        )
      }

      case 'insert_break': {
        const type = String(args.type ?? args.breakType ?? 'page')
        const at = parseAnchor(args.after ?? args.at ?? args.position)
        if (typeof at === 'object') return { content: at.error, isError: true }
        const breakType =
          type === 'sectionContinuous'
            ? ('sectionContinuous' as const)
            : type === 'section'
              ? ('section' as const)
              : type === 'line'
                ? ('line' as const)
                : ('page' as const)
        return stageOrApply(
          ctx,
          { kind: 'insertBreak', at, breakType },
          `Insert a ${breakType} break ${describeAnchor(at)}`,
        )
      }

      case 'insert_hyperlink': {
        const url = requireString(args, 'url')
        if (!url) return { content: 'insert_hyperlink requires a "url".', isError: true }
        // `text` is the link label here, not a target, so it must not be read
        // as one — parseTarget ignores it by design.
        const target = parseTarget(args)
        if ('error' in target) return { content: target.error, isError: true }
        const text = typeof args.text === 'string' && args.text ? args.text : undefined
        return stageOrApply(
          ctx,
          { kind: 'insertHyperlink', target, url, text },
          `Link ${describeTarget(target)} to ${url}`,
        )
      }

      case 'replace_all': {
        const find = requireString(args, 'find')
        const replace = args.replace
        if (!find) return { content: 'replace_all requires "find".', isError: true }
        if (typeof replace !== 'string') {
          return { content: 'replace_all requires "replace" (use "" to delete).', isError: true }
        }
        return stageOrApply(
          ctx,
          {
            kind: 'replaceAll',
            find,
            replace,
            matchCase: args.matchCase === true,
            wholeWord: args.wholeWord === true,
          },
          `Replace every "${find}" with "${replace}"`,
        )
      }

      case 'set_header_footer': {
        const part = String(args.part ?? '').toLowerCase() === 'header' ? 'header' : 'footer'
        const text = args.text
        if (typeof text !== 'string') {
          return {
            content: 'set_header_footer requires "text" (use "" for a page number alone).',
            isError: true,
          }
        }
        const alignment =
          typeof args.alignment === 'string' ? resolveAlignment(args.alignment) : null
        return stageOrApply(
          ctx,
          {
            kind: 'setHeaderFooter',
            part,
            text,
            alignment: (alignment ?? undefined) as TextAlignment | undefined,
            pageNumber: args.pageNumber === true,
          },
          `Set the ${part}`,
        )
      }

      case 'set_page_setup': {
        const all = given(args.margins) ? Number(args.margins) : Number.NaN
        const edge = (key: string): number | undefined => {
          if (given(args[key])) {
            const v = Number(args[key])
            if (Number.isFinite(v)) return v
          }
          return Number.isFinite(all) ? all : undefined
        }
        const margins = {
          top: edge('marginTop'),
          bottom: edge('marginBottom'),
          left: edge('marginLeft'),
          right: edge('marginRight'),
        }
        const named = Object.entries(margins).filter(([, v]) => v !== undefined)
        const orientation =
          args.orientation === 'landscape' || args.orientation === 'portrait'
            ? args.orientation
            : undefined
        const requested =
          typeof args.pageSize === 'string' ? args.pageSize.toLowerCase().trim() : ''
        if (requested && !PAGE_SIZES.includes(requested as (typeof PAGE_SIZES)[number])) {
          return {
            content: `Unknown pageSize "${requested}". Use ${PAGE_SIZES.join(', ')}.`,
            isError: true,
          }
        }
        const pageSize = requested ? (requested as (typeof PAGE_SIZES)[number]) : undefined
        if (!orientation && !pageSize && named.length === 0) {
          return {
            content: 'set_page_setup needs an orientation, a pageSize, or at least one margin.',
            isError: true,
          }
        }
        return stageOrApply(
          ctx,
          {
            kind: 'setPageSetup',
            setup: {
              orientation,
              pageSize,
              ...(named.length > 0 ? { margins: Object.fromEntries(named) } : {}),
            },
          },
          'Change the page setup',
        )
      }

      case 'read_formatting': {
        if (!adapter.readFormatting) {
          return { content: 'Formatting cannot be read in this application.', isError: true }
        }
        if (adapter.host === 'powerpoint') {
          // The host-neutral report takes a TextTarget; PowerPoint's addressing
          // rides in `paragraphs` as [slide] or [slide, shape], which is the
          // convention its adapter documents.
          const find = args.find ?? args.query ?? args.search
          let target: TextTarget
          if (typeof find === 'string' && find.trim()) {
            target = { kind: 'search', search: find }
          } else if (given(args.slide)) {
            const slide = slideNumberArg(args)
            if ('error' in slide) return { content: slide.error, isError: true }
            if (given(args.shape)) {
              const shape = shapeNumberArg(args)
              if ('error' in shape) return { content: shape.error, isError: true }
              target = { kind: 'paragraphs', paragraphs: [slide.value, shape.value] }
            } else {
              target = { kind: 'paragraphs', paragraphs: [slide.value] }
            }
          } else if (given(args.shape)) {
            return {
              content: 'A shape number needs its slide: pass "slide" as well as "shape".',
              isError: true,
            }
          } else {
            target = { kind: 'selection' }
          }
          return { content: await adapter.readFormatting(target), isError: false }
        }
        const target = parseTarget(args)
        if ('error' in target) return { content: target.error, isError: true }
        return { content: await adapter.readFormatting(target), isError: false }
      }

      // ── PowerPoint writes ──
      case 'set_shape_text': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const shape = shapeNumberArg(args)
        if ('error' in shape) return { content: shape.error, isError: true }
        const text = typeof args.text === 'string' ? args.text : null
        if (text === null) return { content: 'set_shape_text requires "text".', isError: true }
        return stageOrApply(
          ctx,
          { kind: 'setShapeText', slide: slide.value, shape: shape.value, text },
          `Set the text of shape ${shape.value} on slide ${slide.value}`,
        )
      }

      case 'set_table_cell_text': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const shape = shapeNumberArg(args)
        if ('error' in shape) return { content: shape.error, isError: true }
        const row = requireIndex(args, 'row')
        const col = requireIndex(args, 'col')
        if (row === null) {
          return { content: 'set_table_cell_text needs a zero-based "row".', isError: true }
        }
        if (col === null) {
          return { content: 'set_table_cell_text needs a zero-based "col".', isError: true }
        }
        const text = typeof args.text === 'string' ? args.text : null
        if (text === null) {
          return { content: 'set_table_cell_text requires "text".', isError: true }
        }
        return stageOrApply(
          ctx,
          { kind: 'setTableCellText', slide: slide.value, shape: shape.value, row, col, text },
          `Set table cell ${row + 1},${col + 1} on slide ${slide.value}`,
        )
      }

      case 'add_slide': {
        const rawLayout =
          typeof args.layout === 'string' && args.layout.trim() ? args.layout.trim() : undefined
        const layout = rawLayout ? resolveSlideLayout(rawLayout) : undefined
        if (rawLayout && !layout) {
          return {
            content: `Unknown layout "${rawLayout}". Use titleSlide, titleAndContent, sectionHeader, twoContent, comparison, titleOnly, blank, contentWithCaption, or pictureWithCaption.`,
            isError: true,
          }
        }
        const title = typeof args.title === 'string' ? args.title : undefined
        const body = typeof args.body === 'string' ? args.body : undefined
        return stageOrApply(
          ctx,
          { kind: 'addSlide', layout: layout ?? undefined, title, body },
          `Add a slide${layout ? ` (${layout})` : ''}`,
        )
      }

      case 'delete_slides': {
        const indices = asIndexList(args.slides ?? args.slide)
        if (!indices) {
          return {
            content: 'delete_slides needs slide numbers: "slide" or "slides".',
            isError: true,
          }
        }
        return stageOrApply(
          ctx,
          { kind: 'deleteSlides', slides: indices },
          `Delete ${indices.length === 1 ? `slide ${indices[0]}` : `slides ${indices.join(', ')}`}`,
        )
      }

      case 'duplicate_slide': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        return stageOrApply(
          ctx,
          { kind: 'duplicateSlide', slide: slide.value },
          `Duplicate slide ${slide.value}`,
        )
      }

      case 'move_slide': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const to = requireIndex(args, 'to')
        if (to === null) {
          return { content: 'move_slide needs a zero-based "to" position.', isError: true }
        }
        return stageOrApply(
          ctx,
          { kind: 'moveSlide', slide: slide.value, to },
          `Move slide ${slide.value} to position ${to}`,
        )
      }

      case 'set_slide_size': {
        const width = given(args.width) ? Number(args.width) : Number.NaN
        const height = given(args.height) ? Number(args.height) : Number.NaN
        if (!Number.isFinite(width) || !Number.isFinite(height)) {
          return {
            content: 'set_slide_size needs numeric "width" and "height" in inches.',
            isError: true,
          }
        }
        return stageOrApply(
          ctx,
          { kind: 'setSlideSize', width, height },
          `Set the slide size to ${width} × ${height} in`,
        )
      }

      case 'add_text_box': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const text = typeof args.text === 'string' ? args.text : null
        if (text === null) return { content: 'add_text_box requires "text".', isError: true }
        const geometry = geometryArgs(args)
        if (geometry && 'error' in geometry) return { content: geometry.error, isError: true }
        return stageOrApply(
          ctx,
          { kind: 'addTextBox', slide: slide.value, text, geometry },
          `Add a text box to slide ${slide.value}`,
        )
      }

      case 'add_shape': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const rawShape = String(args.shapeType ?? args.type ?? '')
        const shapeType = rawShape.trim() ? resolveGeometricShape(rawShape) : null
        if (!shapeType) {
          return {
            content: `Unknown shapeType "${rawShape || '(missing)'}". Use ${GEOMETRIC_SHAPE_NAMES.join(', ')}.`,
            isError: true,
          }
        }
        const geometry = geometryArgs(args)
        if (geometry && 'error' in geometry) return { content: geometry.error, isError: true }
        const fillColor =
          typeof args.fillColor === 'string' && args.fillColor.trim()
            ? (resolveColor(args.fillColor) ?? undefined)
            : undefined
        if (typeof args.fillColor === 'string' && args.fillColor.trim() && !fillColor) {
          return { content: `"${args.fillColor}" is not a colour (use #RRGGBB).`, isError: true }
        }
        const lineColor =
          typeof args.lineColor === 'string' && args.lineColor.trim()
            ? (resolveColor(args.lineColor) ?? undefined)
            : undefined
        if (typeof args.lineColor === 'string' && args.lineColor.trim() && !lineColor) {
          return { content: `"${args.lineColor}" is not a colour (use #RRGGBB).`, isError: true }
        }
        const lineWidth = given(args.lineWidth) ? Number(args.lineWidth) : undefined
        if (lineWidth !== undefined && (!Number.isFinite(lineWidth) || lineWidth <= 0)) {
          return { content: 'lineWidth must be a positive number of points.', isError: true }
        }
        return stageOrApply(
          ctx,
          {
            kind: 'addShape',
            slide: slide.value,
            shapeType,
            geometry,
            text: typeof args.text === 'string' ? args.text : undefined,
            fillColor,
            lineColor,
            lineWidth,
          },
          `Add a ${shapeType} to slide ${slide.value}`,
        )
      }

      case 'add_image': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        // An attached image is used in preference to inline data, and its own
        // type replaces mimeType: the host knows what the stored bytes are.
        const attachmentId = typeof args.attachmentId === 'string' ? args.attachmentId.trim() : ''
        let data = typeof args.data === 'string' ? args.data.trim() : ''
        let mimeType = typeof args.mimeType === 'string' ? args.mimeType : undefined
        if (attachmentId) {
          try {
            const image = await getAttachmentBytes(attachmentId)
            data = base64FromBytes(image.buffer)
            mimeType = image.mimeType
          } catch {
            // The host wipes its attachment store on startup, so an id from an
            // earlier session is simply gone. Any other failure reads the same
            // to the model: fetch it again or make a new one.
            return {
              content:
                'The attached image is no longer available (the host may have restarted). Capture or generate it again.',
              isError: true,
            }
          }
        }
        if (!data) {
          return {
            content:
              'add_image requires "data" as base64 image bytes (no data: prefix) or an "attachmentId" from an earlier tool result.',
            isError: true,
          }
        }
        const geometry = geometryArgs(args)
        if (geometry && 'error' in geometry) return { content: geometry.error, isError: true }
        return stageOrApply(
          ctx,
          {
            kind: 'addImage',
            slide: slide.value,
            data,
            mimeType,
            geometry,
            altText: typeof args.altText === 'string' ? args.altText : undefined,
          },
          `Add a picture to slide ${slide.value}`,
        )
      }

      case 'add_table': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const rows = normalizeTableRows(args.rows ?? args.data ?? args.values)
        if (!rows) {
          return {
            content: 'add_table needs "rows" as an array of arrays of cell text.',
            isError: true,
          }
        }
        const geometry = geometryArgs(args)
        if (geometry && 'error' in geometry) return { content: geometry.error, isError: true }
        const columns = Math.max(...rows.map((r) => r.length))
        return stageOrApply(
          ctx,
          {
            kind: 'addTable',
            slide: slide.value,
            rows,
            headerRow: args.headerRow !== false,
            geometry,
          },
          `Add a ${rows.length}×${columns} table to slide ${slide.value}`,
        )
      }

      case 'format_slide_text': {
        const target = parseSlideTarget(args)
        if ('error' in target) return { content: target.error, isError: true }
        const { formatting, problems } = slideFormattingArgs(args)
        if (!hasAnySlideFormatting(formatting)) {
          return {
            content:
              problems.length > 0
                ? `Nothing was changed. ${problems.join('; ')}.`
                : `format_slide_text needs at least one property to change (${SLIDE_FORMATTING_KEYS.join(', ')}).`,
            isError: true,
          }
        }
        const outcome = await Promise.resolve(
          stageOrApply(
            ctx,
            { kind: 'formatSlideText', target, formatting },
            `Format ${describeSlideTarget(target)}`,
          ),
        )
        return problems.length > 0
          ? {
              content: `${outcome.content}\nNot applied: ${problems.join('; ')}.`,
              isError: outcome.isError,
            }
          : outcome
      }

      case 'delete_shape': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const shape = shapeNumberArg(args)
        if ('error' in shape) return { content: shape.error, isError: true }
        return stageOrApply(
          ctx,
          { kind: 'deleteShape', slide: slide.value, shape: shape.value },
          `Delete shape ${shape.value} on slide ${slide.value}`,
        )
      }

      case 'set_slide_background': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const type = String(args.type ?? args.fill ?? 'solid').toLowerCase()
        let fill: SlideBackgroundFill
        if (type === 'solid') {
          const color = typeof args.color === 'string' ? args.color.trim() : ''
          if (!color) {
            return { content: 'A solid background needs a "color".', isError: true }
          }
          fill = { type: 'solid', color }
        } else if (type === 'gradient') {
          // Stops and angle are not modelled: the API only chooses the gradient
          // type, so extra arguments are ignored rather than validated.
          fill = { type: 'gradient' }
        } else if (type === 'pattern') {
          const pattern = typeof args.pattern === 'string' ? args.pattern.trim() : ''
          const foregroundColor =
            typeof args.foregroundColor === 'string' ? args.foregroundColor.trim() : ''
          const backgroundColor =
            typeof args.backgroundColor === 'string' ? args.backgroundColor.trim() : ''
          if (!pattern || !foregroundColor || !backgroundColor) {
            return {
              content:
                'A pattern background needs "pattern", "foregroundColor", and "backgroundColor".',
              isError: true,
            }
          }
          fill = { type: 'pattern', pattern, foregroundColor, backgroundColor }
        } else if (type === 'picture') {
          const data =
            typeof args.image === 'string'
              ? args.image.trim()
              : typeof args.data === 'string'
                ? args.data.trim()
                : ''
          if (!data) {
            return { content: 'A picture background needs "image" as base64 data.', isError: true }
          }
          fill = {
            type: 'picture',
            data,
            mimeType: typeof args.imageMimeType === 'string' ? args.imageMimeType : undefined,
          }
        } else {
          return {
            content: `Unknown background type "${type}". Use solid, gradient, pattern, or picture.`,
            isError: true,
          }
        }
        return stageOrApply(
          ctx,
          { kind: 'setSlideBackground', slide: slide.value, fill },
          `Set the background of slide ${slide.value}`,
        )
      }

      case 'set_alt_text': {
        const slide = slideNumberArg(args)
        if ('error' in slide) return { content: slide.error, isError: true }
        const shape = shapeNumberArg(args)
        if ('error' in shape) return { content: shape.error, isError: true }
        const altText = typeof args.altText === 'string' ? args.altText : null
        if (altText === null) return { content: 'set_alt_text requires "altText".', isError: true }
        return stageOrApply(
          ctx,
          {
            kind: 'setAltText',
            slide: slide.value,
            shape: shape.value,
            altText,
            title: typeof args.title === 'string' ? args.title : undefined,
          },
          `Set alt text on shape ${shape.value} of slide ${slide.value}`,
        )
      }

      case 'add_slide_hyperlink': {
        const url = requireString(args, 'url')
        if (!url) return { content: 'add_slide_hyperlink requires a "url".', isError: true }
        const target = parseSlideTarget(args)
        if ('error' in target) return { content: target.error, isError: true }
        return stageOrApply(
          ctx,
          {
            kind: 'addSlideHyperlink',
            target,
            url,
            text: typeof args.text === 'string' && args.text ? args.text : undefined,
          },
          `Link ${describeSlideTarget(target)} to ${url}`,
        )
      }

      // ── Excel writes ──
      case 'write_range': {
        const cells = normalizeValueCells(args.cells)
        if (!cells)
          return { content: 'write_range needs a "cells" array of {cell, value}.', isError: true }
        return stageOrApply(
          ctx,
          { kind: 'setCellValues', sheet: String(args.sheet ?? ''), cells },
          `Write ${cells.length} value(s)`,
        )
      }
      case 'write_formula': {
        const cells = normalizeFormulaCells(args.cells)
        if (!cells) {
          return {
            content: 'write_formula needs a "cells" array of {cell, formula}.',
            isError: true,
          }
        }
        return stageOrApply(
          ctx,
          { kind: 'setCellFormulas', sheet: String(args.sheet ?? ''), cells },
          `Write ${cells.length} formula(s)`,
        )
      }
      case 'format_range': {
        const range = requireString(args, 'range')
        if (!range) return { content: 'format_range requires a "range".', isError: true }
        const { range: _r, ...formatting } = args
        return stageOrApply(
          ctx,
          { kind: 'applyFormatting', rangeId: range, formatting },
          `Format ${range}`,
        )
      }

      default:
        return { content: `Unknown tool: ${name}`, isError: true }
    }
  } catch (e) {
    const message = (e as Error).message ?? String(e)
    return { content: `Tool "${name}" failed: ${message}`, isError: true }
  }

  function stageOrApply(
    toolCtx: ToolContext,
    edit: Edit,
    description: string,
  ): Promise<ToolOutcome> | ToolOutcome {
    if (mode === 'propose') {
      toolCtx.propose(edit, description)
      return {
        content: `Proposed: ${description}. It is staged for the user to review and has NOT been applied. Tell the user what you are proposing and why — do not say the document has changed.`,
        isError: false,
      }
    }
    // `applyEdits` is optional on the adapter contract because read-only hosts
    // exist. Word and Excel both implement it, so this is unreachable here —
    // but a thrown TypeError on `undefined` would surface as "Tool failed" with
    // no explanation, and a shell that ever does ship a read-only adapter
    // deserves the real reason.
    const apply = toolCtx.adapter.applyEdits
    if (!apply) {
      return { content: `This host cannot be edited, so "${name}" did nothing.`, isError: true }
    }
    return apply.call(toolCtx.adapter, [edit]).then((r) => ({
      content: r.ok ? r.summary : `Edit rejected: ${r.summary}`,
      isError: !r.ok,
    }))
  }
}

function normalizeValueCells(raw: unknown): CellValue[] | null {
  if (!Array.isArray(raw)) return null
  const out: CellValue[] = []
  for (const item of raw) {
    if (!item || typeof item !== 'object') return null
    const o = item as Record<string, unknown>
    if (typeof o.cell !== 'string') return null
    const v = o.value
    out.push({
      cell: o.cell,
      value:
        typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean' || v === null
          ? v
          : String(v ?? ''),
    })
  }
  return out.length > 0 ? out : null
}

function normalizeFormulaCells(raw: unknown): CellFormula[] | null {
  if (!Array.isArray(raw)) return null
  const out: CellFormula[] = []
  for (const item of raw) {
    if (!item || typeof item !== 'object') return null
    const o = item as Record<string, unknown>
    if (typeof o.cell !== 'string' || typeof o.formula !== 'string') return null
    // A model that omits the leading = writes a text cell that looks right and
    // computes nothing.
    const formula = o.formula.startsWith('=') ? o.formula : `=${o.formula}`
    out.push({ cell: o.cell, formula })
  }
  return out.length > 0 ? out : null
}
