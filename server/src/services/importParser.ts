/**
 * Rule-based import: turns an existing SOP into the standard structure without AI.
 *
 * It reads the document's own structure: headings ("Purpose", "Scope", "PPE",
 * "Procedure"...) choose the section, numbered lists become steps, sub-headings
 * inside the procedure become phase sections, and each image goes on the step it
 * sits under. Works best on Word files that use heading styles and numbered lists;
 * PDFs and plain text go through the same rules after their lines are grouped.
 */
import type { Category } from '../../../shared/types';
import type { GeneratedSop } from './ai';
import type { ExtractedDocument } from './documents';

/* ------------------------------------------------------------------ blocks */

interface Cell {
  text: string;
  images: number[];
}

type Block =
  | { type: 'heading'; level: number; text: string; page?: number }
  | { type: 'para'; text: string; bold: boolean; page?: number }
  | { type: 'li'; ordered: boolean; depth: number; text: string; page?: number }
  | { type: 'table'; rows: Cell[][]; page?: number }
  | { type: 'image'; index: number; page?: number };

const IMAGE_MARK = /\[\[IMAGE (\d+)\]\]/g;

/* --------------------------------------------------------- Word (HTML) */

interface HNode {
  tag: string;
  children: (HNode | string)[];
}

const VOID = new Set(['br', 'img', 'hr']);

function parseHtml(html: string): HNode {
  const root: HNode = { tag: 'root', children: [] };
  const stack: HNode[] = [root];
  const re = /<(\/?)([a-zA-Z0-9]+)[^>]*?(\/?)>|([^<]+)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(html))) {
    const top = stack[stack.length - 1];
    if (m[4] !== undefined) {
      top.children.push(decode(m[4]));
      continue;
    }
    const tag = m[2].toLowerCase();
    if (m[1]) {
      // closing tag: pop back to the matching element if it is open
      const i = stack.map((n) => n.tag).lastIndexOf(tag);
      if (i > 0) stack.length = i;
      continue;
    }
    if (tag === 'br') {
      top.children.push('\n');
      continue;
    }
    const node: HNode = { tag, children: [] };
    top.children.push(node);
    if (!VOID.has(tag) && !m[3]) stack.push(node);
  }
  return root;
}

function decode(s: string): string {
  return s
    .replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&#(\d+);/g, (_m, n: string) => String.fromCodePoint(Number(n)))
    .replace(/&amp;/g, '&');
}

/** Inline text of a node with **bold** kept; nested lists are left out (they are walked separately). */
function inline(node: HNode | string, plain = false): string {
  if (typeof node === 'string') return node;
  if (node.tag === 'ul' || node.tag === 'ol' || node.tag === 'table') return '';
  const inner = node.children.map((c) => inline(c, plain)).join('');
  if (!plain && (node.tag === 'strong' || node.tag === 'b') && inner.trim()) return `**${inner.trim()}** `;
  if (node.tag === 'p' || node.tag === 'div') return `${inner}\n`;
  return inner;
}

const clean = (s: string) =>
  s
    .replace(/\*\*\s*\*\*/g, '')
    .replace(/[ \t ]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .replace(/\n{2,}/g, '\n')
    .replace(/\*\*([^*]+?)\s+\*\*/g, '**$1**')
    .trim();

/** Pull [[IMAGE n]] markers out of text. */
function takeImages(text: string): { text: string; images: number[] } {
  const images: number[] = [];
  const rest = text.replace(IMAGE_MARK, (_m, n: string) => {
    images.push(Number(n));
    return ' ';
  });
  return { text: clean(rest), images };
}

function isAllBold(text: string): boolean {
  const t = text.trim();
  return /^\*\*[^*]+\*\*[:.]?$/.test(t);
}

function blocksFromHtml(html: string): Block[] {
  const out: Block[] = [];
  const walk = (n: HNode) => {
    for (const c of n.children) {
      if (typeof c === 'string') {
        const { text, images } = takeImages(c);
        if (text) out.push({ type: 'para', text, bold: false });
        images.forEach((index) => out.push({ type: 'image', index }));
        continue;
      }
      const h = /^h([1-6])$/.exec(c.tag);
      if (h) {
        const { text, images } = takeImages(inline(c, true));
        if (text) out.push({ type: 'heading', level: Number(h[1]), text });
        images.forEach((index) => out.push({ type: 'image', index }));
      } else if (c.tag === 'p') {
        const raw = inline(c);
        const parts = raw.split(/(\[\[IMAGE \d+\]\])/);
        for (const part of parts) {
          const img = /^\[\[IMAGE (\d+)\]\]$/.exec(part);
          if (img) out.push({ type: 'image', index: Number(img[1]) });
          else {
            const text = clean(part);
            if (text) out.push({ type: 'para', text, bold: isAllBold(text) });
          }
        }
      } else if (c.tag === 'ul' || c.tag === 'ol') {
        list(c, 0);
      } else if (c.tag === 'table') {
        table(c);
      } else {
        walk(c);
      }
    }
  };
  const list = (n: HNode, depth: number) => {
    const ordered = n.tag === 'ol';
    for (const li of n.children) {
      if (typeof li === 'string' || li.tag !== 'li') continue;
      const { text, images } = takeImages(inline(li));
      if (text) out.push({ type: 'li', ordered, depth, text });
      images.forEach((index) => out.push({ type: 'image', index }));
      for (const sub of li.children) if (typeof sub !== 'string' && (sub.tag === 'ul' || sub.tag === 'ol')) list(sub, depth + 1);
      for (const sub of li.children) if (typeof sub !== 'string' && sub.tag === 'table') table(sub);
    }
  };
  const table = (n: HNode) => {
    const rows: Cell[][] = [];
    const findRows = (x: HNode) => {
      for (const c of x.children) {
        if (typeof c === 'string') continue;
        if (c.tag === 'tr') {
          rows.push(
            c.children
              .filter((td): td is HNode => typeof td !== 'string' && (td.tag === 'td' || td.tag === 'th'))
              .map((td) => {
                const lists: string[] = [];
                const collect = (y: HNode, depth: number) => {
                  for (const z of y.children) {
                    if (typeof z === 'string') continue;
                    if (z.tag === 'ul' || z.tag === 'ol') {
                      for (const li of z.children) if (typeof li !== 'string' && li.tag === 'li') {
                        lists.push(`${'  '.repeat(depth)}- ${clean(inline(li))}`);
                        collect(li, depth + 1);
                      }
                    } else if (z.tag !== 'li') collect(z, depth);
                  }
                };
                collect(td, 0);
                const { text, images } = takeImages([inline(td), ...lists].join('\n'));
                return { text, images };
              }),
          );
        } else if (c.tag !== 'table') findRows(c);
      }
    };
    findRows(n);
    if (rows.length) out.push({ type: 'table', rows });
  };
  walk(parseHtml(html));
  return out.map(promote);
}

/* ------------------------------------------------- PDF and plain text */

const BULLET = /^[•●▪◦■□◆○➢►‣∙·\-–*]\s+/;
const NUMBERED = /^(?:step\s*)?(\d{1,3})[.):]\s+|^step\s*(\d{1,3})\s*[-–:]?\s+/i;
const LETTERED = /^[a-z][.)]\s+/;
const PAGE_NO = /^(?:page\s*)?\d+(?:\s*(?:of|\/)\s*\d+)?$/i;

function blocksFromLines(pages: string[], markdown: boolean): Block[] {
  const pageLines = pages.map((p) => p.split('\n').map((l) => l.replace(/\s+$/, '')));
  // Running headers and footers: the same line on at least half the pages.
  const repeated = new Set<string>();
  if (pageLines.length >= 2) {
    const count = new Map<string, number>();
    for (const lines of pageLines) for (const l of new Set(lines.map((x) => x.trim()).filter(Boolean))) count.set(l, (count.get(l) ?? 0) + 1);
    const min = Math.max(2, Math.ceil(pageLines.length / 2));
    for (const [l, n] of count) if (n >= min) repeated.add(l);
  }

  // Wrapped lines run close to the full text width; a clearly shorter line ends its paragraph
  // (PDFs lose bullet characters, so short list items otherwise run together).
  const lengths = pageLines
    .flat()
    .map((l) => l.trim().length)
    .filter((n) => n > 0)
    .sort((a, b) => a - b);
  const wrapWidth = lengths.length ? lengths[Math.floor(lengths.length * 0.9)] : 80;

  const out: Block[] = [];
  let open: (Block & { type: 'para' | 'li' }) | null = null;
  const flush = () => {
    if (open) {
      open.text = clean(open.text);
      if (open.type === 'para') open.bold = false;
      if (open.text) out.push(open);
    }
    open = null;
  };

  pageLines.forEach((lines, pi) => {
    const page = pi + 1;
    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line) {
        flush();
        continue;
      }
      if (repeated.has(line) || PAGE_NO.test(line)) continue;
      const md = markdown ? /^(#{1,6})\s+(.*)$/.exec(line) : null;
      if (md) {
        flush();
        out.push({ type: 'heading', level: md[1].length, text: md[2].trim(), page });
        continue;
      }
      const indent = rawLine.length - rawLine.trimStart().length;
      if (BULLET.test(line) || NUMBERED.test(line) || LETTERED.test(line)) {
        flush();
        const ordered = !BULLET.test(line);
        const depth = LETTERED.test(line) && !NUMBERED.test(line) ? 1 : indent >= 4 ? 1 : 0;
        open = { type: 'li', ordered, depth, text: line, page };
        if (line.length < wrapWidth * 0.7) flush();
        continue;
      }
      if (looksLikeHeadingLine(line)) {
        flush();
        out.push({ type: 'heading', level: headingLevel(line), text: line, page });
        continue;
      }
      if (open) open.text += ` ${line}`;
      else open = { type: 'para', text: line, bold: false, page };
      if (line.length < wrapWidth * 0.7) flush();
    }
    flush();
  });
  return out.map(promote);
}

function looksLikeHeadingLine(line: string): boolean {
  if (line.length > 70 || /[.,;]$/.test(line)) return false;
  const text = stripNumbering(line);
  const words = text.split(/\s+/).length;
  if (words > 8) return false;
  const letters = text.replace(/[^A-Za-z]/g, '');
  const shouty = letters.length >= 3 && letters === letters.toUpperCase();
  const numbered = /^\d+\.\d+(\.\d+)*\.?\s+\S/.test(line) || /^\d+\.0\.?\s+\S/.test(line);
  // A section word alone isn't enough ("Wear safety boots"): it must also look like a heading.
  if (classify(text) && (shouty || numbered || line.endsWith(':') || words <= 2)) return true;
  return numbered || shouty;
}

function headingLevel(line: string): number {
  const m = /^(\d+(?:\.\d+)*)\.?\s/.exec(line);
  if (!m) return 2;
  const parts = m[1].split('.').filter((p, i) => i === 0 || p !== '0');
  return Math.min(6, parts.length + 1);
}

/* ------------------------------------------ paragraph → heading / list item */

function stripNumbering(text: string): string {
  return text
    .replace(/\*\*/g, '')
    .replace(/^(?:section\s+)?\d+(?:\.\d+)*\.?\s+/i, '')
    .replace(/^[A-Z][.)]\s+/, '')
    .replace(/[:\s]+$/, '')
    .trim();
}

/** Word documents often fake headings with bold or numbered paragraphs, and lists with typed numbers. */
function promote(b: Block): Block {
  if (b.type === 'li') {
    const plain = stripMarker(b.text).replace(/\*\*/g, '').trim();
    const words = plain.split(/\s+/).length;
    const shouty = /[A-Z]/.test(plain) && plain === plain.toUpperCase();
    if (b.depth === 0 && words <= 3 && !/[.;,]$/.test(plain) && classify(plain.replace(/:$/, '')) && (shouty || isAllBold(b.text) || plain.endsWith(':') || words <= 2)) {
      return { type: 'heading', level: 2, text: plain.replace(/:$/, ''), page: b.page };
    }
    return b;
  }
  if (b.type !== 'para') return b;
  const text = b.text;
  const plain = text.replace(/\*\*/g, '').trim();
  const words = plain.split(/\s+/).length;
  // "4.0 PROCEDURE", "Purpose:", bold one-liners, ALL CAPS one-liners
  if (plain.length <= 80 && words <= 10 && !/[.;,]$/.test(plain)) {
    if (classify(stripNumbering(plain)) && (b.bold || /^\d+(\.\d+)*\.?\s/.test(plain) || plain.endsWith(':') || plain === plain.toUpperCase() || words <= 2)) {
      return { type: 'heading', level: headingLevel(plain), text: plain, page: b.page };
    }
    if (/^\d+\.\d+(\.\d+)*\.?\s+\S/.test(plain) || /^\d+\.0\.?\s+\S/.test(plain)) {
      return { type: 'heading', level: headingLevel(plain), text: plain, page: b.page };
    }
    const letters = plain.replace(/[^A-Za-z]/g, '');
    if (b.bold || (letters.length >= 3 && letters === letters.toUpperCase() && words <= 8)) {
      return { type: 'heading', level: 3, text: plain.replace(/:$/, ''), page: b.page };
    }
  }
  if (BULLET.test(plain)) return { type: 'li', ordered: false, depth: 0, text, page: b.page };
  if (NUMBERED.test(plain)) return { type: 'li', ordered: true, depth: 0, text, page: b.page };
  if (LETTERED.test(plain)) return { type: 'li', ordered: true, depth: 1, text, page: b.page };
  return b;
}

/* ---------------------------------------------------------- section names */

type Section = 'purpose' | 'scope' | 'responsibilities' | 'safety' | 'tools' | 'procedure' | 'notes' | 'skip';

const SECTION_WORDS: [Section, RegExp][] = [
  ['skip', /\b(revision|revisions|document history|change history|change log|approvals?|sign[- ]?offs?|signatures?|table of contents|contents|document control|distribution)\b/],
  ['purpose', /\b(purpose|objectives?|intent|aim|overview|introduction|summary|background)\b/],
  ['scope', /\b(scope|applicability|application|applies to)\b/],
  ['responsibilities', /\b(responsibilit(y|ies)|roles?|accountabilit(y|ies)|who)\b/],
  ['safety', /\b(safety|ppe|personal protective|hazards?|precautions?|warnings?|health|risks?)\b/],
  ['tools', /\b(equipment|tools?|materials?|systems?|resources|supplies|prerequisites?|requirements|what you need|required items)\b/],
  ['procedure', /\b(procedures?|process|instructions?|steps|method|work instructions?|how to|operation|tasks?)\b/],
  ['notes', /\b(definitions?|glossary|references?|related documents?|forms?|records?|appendix|appendices|notes?|attachments?|documentation|exceptions?|troubleshooting|contacts?|escalation|training|abbreviations|terms)\b/],
];

function classify(heading: string): Section | null {
  const h = heading.toLowerCase().replace(/[^a-z0-9 &/-]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!h || h.split(' ').length > 6) return null;
  for (const [section, re] of SECTION_WORDS) if (re.test(h)) return section;
  return null;
}

/* ---------------------------------------------------------------- callouts */

const CALLOUT_WORDS: Record<string, GeneratedSop['steps'][number]['callout_type']> = {
  danger: 'danger',
  warning: 'warning',
  caution: 'caution',
  important: 'caution',
  note: 'note',
  notes: 'note',
  tip: 'tip',
  hint: 'tip',
};
const CALLOUT_RE = /(?:^|\s)\**\s*(DANGER|WARNING|CAUTION|IMPORTANT|NOTES?|TIP|HINT)\s*\**\s*[:!\-–]\s*\**\s*/i;

function splitCallout(text: string): { text: string; callout: { type: GeneratedSop['steps'][number]['callout_type']; text: string } | null } {
  const m = CALLOUT_RE.exec(text);
  if (!m) return { text, callout: null };
  // only treat as a callout when the keyword is a label (start of text, or upper case mid-text)
  if (m.index > 0 && m[1] !== m[1].toUpperCase()) return { text, callout: null };
  const before = text.slice(0, m.index).trim();
  const after = text.slice(m.index + m[0].length).replace(/\*\*/g, '').trim();
  if (!after) return { text, callout: null };
  return { text: before, callout: { type: CALLOUT_WORDS[m[1].toLowerCase()], text: after } };
}

/* --------------------------------------------------------------- metadata */

type Original = NonNullable<GeneratedSop['original']>;

const META: [keyof Original, RegExp][] = [
  ['number', /(?:document|doc\.?|sop|procedure|policy|form)\s*(?:no\.?|number|num\.?|#|id|code|ref(?:erence)?)\s*[:#\-–]?\s*([A-Z0-9][A-Z0-9\-_./]{1,30})/i],
  ['version', /\b(?:revision|rev\.?|version|ver\.?)\s*(?:no\.?|number|level|#)?\s*[:#\-–]?\s*([A-Z]?\d[\w.\-]{0,8}|[A-Z])(?=\s|$|[,;|])/i],
  ['effectiveDate', /\beffective(?:\s+date)?\s*[:\-–]?\s*([0-9A-Za-z][0-9A-Za-z ,./-]{3,28}?)(?=\s{2,}|\s*\||$|\s+(?:rev|version|owner|approved|author|page)\b)/i],
  ['owner', /\b(?:owner|author|prepared\s+by|written\s+by|created\s+by|originator|process\s+owner)\s*[:\-–]?\s*([A-Za-z][^|\n]{1,58}?)(?=\s{2,}|\s*\||$|\s+(?:date|rev|version|approved)\b)/i],
  ['approver', /\b(?:approved\s+by|approver|authori[sz]ed\s+by)\s*[:\-–]?\s*([A-Za-z][^|\n]{1,58}?)(?=\s{2,}|\s*\||$|\s+(?:date|rev|version)\b)/i],
];

function readMeta(text: string, into: Original): boolean {
  let found = false;
  const plain = text.replace(/\*\*/g, '');
  for (const [key, re] of META) {
    const m = re.exec(plain);
    if (!m) continue;
    found = true;
    if (!into[key]) into[key] = m[1].trim().replace(/[,;:]$/, '');
  }
  return found;
}

/** "Label | Value" rows and "header row / value row" tables. */
function metaFromTable(rows: Cell[][], into: Original): boolean {
  let found = false;
  for (const row of rows) for (let i = 0; i + 1 < row.length; i++) found = readMeta(`${row[i].text}: ${row[i + 1].text}`, into) || found;
  if (rows.length >= 2) for (let j = 0; j < rows[0].length; j++) found = readMeta(`${rows[0][j].text}: ${rows[1][j]?.text ?? ''}`, into) || found;
  return found;
}

/* ----------------------------------------------------------------- tables */

const STEP_HEADER = /^(#|no\.?|step(\s*(no\.?|#))?|seq\.?|action|activity|description|task|instruction|procedure|details?|what|how)$/i;
const ROLE_HEADER = /^(who|role|by|responsib\w*|owner|performed by|person)$/i;

function isHeaderRow(row: Cell[]): boolean {
  return row.every((c) => c.text.length <= 30 && !c.images.length) && row.some((c) => STEP_HEADER.test(c.text.replace(/\*\*/g, '').trim()) || ROLE_HEADER.test(c.text.replace(/\*\*/g, '').trim()));
}

function mdTable(rows: Cell[][]): string {
  const width = Math.max(...rows.map((r) => r.length));
  const line = (r: Cell[]) => `| ${Array.from({ length: width }, (_, i) => (r[i]?.text ?? '').replace(/\n/g, ' ').replace(/\|/g, '/')).join(' | ')} |`;
  return [line(rows[0]), `|${' --- |'.repeat(width)}`, ...rows.slice(1).map(line)].join('\n');
}

/* ------------------------------------------------------------- the walker */

type GenStep = GeneratedSop['steps'][number];

interface Parsed {
  title: string;
  purpose: string[];
  scope: string[];
  responsibilities: string[];
  safety: string[];
  tools: string[];
  notes: string[];
  preamble: string[];
  steps: GenStep[];
  attachments: number[];
  original: Original;
}

const SMALL_WORDS = new Set(['a', 'an', 'and', 'as', 'at', 'by', 'for', 'from', 'in', 'into', 'of', 'on', 'or', 'the', 'to', 'with']);

/** "RECEIVING A TRAILER" → "Receiving a Trailer". Mixed-case text is left alone. */
function unshout(text: string): string {
  const letters = text.replace(/[^A-Za-z]/g, '');
  if (letters.length < 4 || letters !== letters.toUpperCase()) return text;
  return text
    .toLowerCase()
    .split(/(\s+)/)
    .map((w, i) => (i > 0 && SMALL_WORDS.has(w) ? w : w.charAt(0).toUpperCase() + w.slice(1)))
    .join('');
}

function stripMarker(text: string): string {
  return text
    .replace(BULLET, '')
    .replace(NUMBERED, '')
    .replace(LETTERED, '')
    .trim();
}

function makeStep(text: string, images: number[] = []): GenStep {
  const { text: rest, callout } = splitCallout(stripMarker(text));
  const body = rest.trim();
  let title = body;
  let instructions = '';
  const plain = body.replace(/\*\*/g, '');
  if (plain.length > 80 || body.includes('\n')) {
    const firstLine = body.split('\n')[0];
    const m = /^(.{8,110}?[.!?])\s+(.+)$/s.exec(firstLine);
    if (m) {
      title = m[1];
      instructions = [m[2], ...body.split('\n').slice(1)].join('\n').trim();
    } else if (firstLine.replace(/\*\*/g, '').length <= 110) {
      title = firstLine;
      instructions = body.split('\n').slice(1).join('\n').trim();
    } else {
      const words = plain.split(/\s+/);
      title = `${words.slice(0, 10).join(' ')}…`;
      instructions = body;
    }
  }
  title = title.replace(/\*\*/g, '').replace(/\.$/, '').trim();
  return {
    kind: 'step',
    title,
    instructions,
    callout_type: callout?.type ?? 'none',
    callout_text: callout?.text ?? '',
    images: [...images],
    highlight: null,
  };
}

function walk(blocks: Block[], force: boolean): Parsed {
  const p: Parsed = {
    title: '',
    purpose: [],
    scope: [],
    responsibilities: [],
    safety: [],
    tools: [],
    notes: [],
    preamble: [],
    steps: [],
    attachments: [],
    original: { number: '', version: '', owner: '', approver: '', effectiveDate: '' },
  };
  let section: Section | 'preamble' | 'unknown' = 'preamble';
  let procedureLevel = 99;
  // Shared with the helpers below (a plain object so TypeScript doesn't narrow it away).
  const st = {
    current: null as GenStep | null,
    phaseHasStep: false,
    pendingImages: [] as number[],
    pendingCallout: null as { type: GenStep['callout_type']; text: string } | null,
  };
  const seenSections = new Set<Section>();

  const procedureHasLists = (from: number) => {
    for (let j = from; j < blocks.length; j++) {
      const b = blocks[j];
      if (b.type === 'heading' && b.level <= procedureLevel && classify(stripNumbering(b.text)) && classify(stripNumbering(b.text)) !== 'procedure') break;
      if (b.type === 'li') return true;
    }
    return false;
  };
  let listsInProcedure = false;

  /** Does the content under a heading (until the next heading at the same level or above) look like steps? */
  const looksLikeSteps = (i: number, level: number) => {
    for (let j = i + 1; j < blocks.length; j++) {
      const b = blocks[j];
      if (b.type === 'heading' && b.level <= level) break;
      if ((b.type === 'li' && b.ordered) || b.type === 'image') return true;
      if (b.type === 'table' && b.rows[0] && isHeaderRow(b.rows[0])) return true;
    }
    return false;
  };

  const addStep = (step: GenStep) => {
    if (st.pendingImages.length) {
      step.images.unshift(...st.pendingImages);
      st.pendingImages = [];
    }
    if (st.pendingCallout && step.callout_type === 'none') {
      step.callout_type = st.pendingCallout.type;
      step.callout_text = st.pendingCallout.text;
      st.pendingCallout = null;
    }
    p.steps.push(step);
    st.current = step;
    st.phaseHasStep = true;
  };
  const addPhase = (title: string) => {
    st.current = null;
    st.phaseHasStep = false;
    p.steps.push({ kind: 'section', title: unshout(stripNumbering(title)), instructions: '', callout_type: 'none', callout_text: '', images: [], highlight: null });
  };
  const appendToStep = (text: string) => {
    if (!st.current) return;
    st.current.instructions = [st.current.instructions, text].filter(Boolean).join('\n\n');
  };
  const setCallout = (c: { type: GenStep['callout_type']; text: string }) => {
    if (st.current && st.current.callout_type === 'none') {
      st.current.callout_type = c.type;
      st.current.callout_text = c.text;
    } else if (st.current) {
      appendToStep(`**${c.type.toUpperCase()}:** ${c.text}`);
    } else st.pendingCallout = c;
  };
  const textTarget = (): string[] | null => {
    switch (section) {
      case 'purpose':
        return p.purpose;
      case 'scope':
        return p.scope;
      case 'responsibilities':
        return p.responsibilities;
      case 'notes':
      case 'unknown':
        return p.notes;
      case 'preamble':
        return p.preamble;
      default:
        return null;
    }
  };

  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i];

    if (b.type === 'heading') {
      const name = stripNumbering(b.text);
      const cls = classify(name);
      if (section === 'procedure' && b.level > procedureLevel) {
        addPhase(b.text);
        continue;
      }
      if (cls === 'procedure') {
        section = 'procedure';
        procedureLevel = b.level;
        listsInProcedure = procedureHasLists(i + 1);
        st.current = null;
        st.phaseHasStep = false;
        // "Receiving procedure" style headings name the phase as well
        if (seenSections.has('procedure') && name.split(/\s+/).length > 1) addPhase(b.text);
        seenSections.add('procedure');
        continue;
      }
      if (cls) {
        section = cls;
        seenSections.add(cls);
        st.current = null;
        continue;
      }
      // Unknown heading
      if (!p.title && section === 'preamble') {
        p.title = unshout(name);
        continue;
      }
      if (section === 'procedure' || force || looksLikeSteps(i, b.level)) {
        if (section !== 'procedure') {
          section = 'procedure';
          procedureLevel = Math.min(procedureLevel, b.level - 1);
          listsInProcedure = procedureHasLists(i + 1);
        }
        addPhase(b.text);
        continue;
      }
      section = 'unknown';
      p.notes.push(`**${name}**`);
      continue;
    }

    if (b.type === 'image') {
      if (section === 'procedure') {
        if (st.current) st.current.images.push(b.index);
        else st.pendingImages.push(b.index);
      } else p.attachments.push(b.index);
      continue;
    }

    if (b.type === 'table') {
      if (section === 'skip') {
        metaFromTable(b.rows, p.original);
        continue;
      }
      if (section === 'preamble' && metaFromTable(b.rows, p.original)) continue;
      if (section === 'procedure') {
        const rows = b.rows.filter((r) => r.some((c) => c.text || c.images.length));
        if (!rows.length) continue;
        const header = isHeaderRow(rows[0]) ? rows[0].map((c) => c.text.replace(/\*\*/g, '').trim()) : null;
        const looksLikeStepTable = header !== null || rows.every((r) => r.length >= 2 && /^\d{1,3}\.?$/.test(r[0].text.trim()));
        if (!looksLikeStepTable) {
          if (st.current) appendToStep(mdTable(rows));
          else addStep(makeStep(mdTable(rows)));
          continue;
        }
        for (const row of header ? rows.slice(1) : rows) {
          let role = '';
          const parts: string[] = [];
          const images: number[] = [];
          row.forEach((cell, ci) => {
            images.push(...cell.images);
            const t = cell.text.trim();
            if (!t || /^\d{1,3}\.?$/.test(t)) return;
            if (header && ROLE_HEADER.test(header[ci] ?? '')) role = t;
            else parts.push(t);
          });
          if (!parts.length && !images.length) continue;
          parts.sort((a, c) => c.length - a.length);
          const [main = '', ...extra] = parts;
          const step = makeStep(main, images);
          step.instructions = [step.instructions, ...extra, role && `**Who:** ${role}`].filter(Boolean).join('\n\n');
          addStep(step);
        }
        continue;
      }
      const target = section === 'safety' ? p.safety : section === 'tools' ? p.tools : null;
      if (target) {
        for (const row of b.rows) {
          const t = row.map((c) => c.text).filter(Boolean).join(' – ');
          if (t && !isHeaderRow(row)) target.push(t.replace(/\*\*/g, ''));
          row.forEach((c) => p.attachments.push(...c.images));
        }
        continue;
      }
      if (section === 'responsibilities' && b.rows.every((r) => r.length === 2)) {
        for (const row of isHeaderRow(b.rows[0]) ? b.rows.slice(1) : b.rows) p.responsibilities.push(`- **${row[0].text.replace(/\*\*/g, '')}**: ${row[1].text}`);
        continue;
      }
      textTarget()?.push(mdTable(b.rows));
      b.rows.forEach((r) => r.forEach((c) => p.attachments.push(...c.images)));
      continue;
    }

    // para / li
    if (section === 'skip') {
      readMeta(b.text, p.original);
      continue;
    }
    if (section === 'preamble' && readMeta(b.text, p.original) && b.text.length < 160) continue;
    if (section === 'preamble' && !p.title && b.type === 'para') {
      const plain = b.text.replace(/\*\*/g, '').trim();
      if (plain.length <= 90 && !/[.;,:]$/.test(plain) && !/standard operating procedure/i.test(plain)) {
        p.title = unshout(plain);
        continue;
      }
    }

    if (section === 'procedure') {
      if (b.type === 'li') {
        if (b.depth === 0 || !st.current) {
          addStep(makeStep(b.text));
        } else {
          const { text, callout } = splitCallout(stripMarker(b.text));
          if (text) appendToStep(`${'  '.repeat(Math.max(0, b.depth - 1))}- ${text}`.trimEnd());
          if (callout) setCallout(callout);
          // keep nested bullets together as one list
          if (st.current) st.current.instructions = st.current.instructions.replace(/\n\n(\s*- )/g, '\n$1');
        }
        continue;
      }
      // paragraph
      const { text, callout } = splitCallout(b.text);
      if (callout && !text) {
        setCallout(callout);
        continue;
      }
      if (listsInProcedure && st.current && st.phaseHasStep) {
        if (text) appendToStep(text);
        if (callout) setCallout(callout);
      } else {
        addStep(makeStep(b.text));
      }
      continue;
    }

    if (section === 'safety' || section === 'tools') {
      const target = section === 'safety' ? p.safety : p.tools;
      const t = stripMarker(b.text).replace(/\*\*/g, '').trim();
      // "The following PPE is required:" introduces the list; it isn't an item.
      if (!t || (b.type === 'para' && t.endsWith(':'))) continue;
      target.push(t.replace(/\.$/, ''));
      continue;
    }

    const target = textTarget();
    if (!target) continue;
    if (b.type === 'li') target.push(`${'  '.repeat(b.depth)}${b.ordered ? '1.' : '-'} ${stripMarker(b.text)}`);
    else target.push(b.text);
  }

  if (st.pendingImages.length) {
    if (st.current) st.current.images.push(...st.pendingImages);
    else p.attachments.push(...st.pendingImages);
  }
  return p;
}

/** Join text pieces: list items stay on consecutive lines, everything else gets a blank line. */
function joinMd(parts: string[]): string {
  let out = '';
  parts.forEach((part, i) => {
    if (i === 0) out = part;
    else {
      const isItem = /^\s*(-|\d+\.)\s/.test(part);
      const prevItem = /^\s*(-|\d+\.)\s/.test(parts[i - 1]);
      out += isItem && prevItem ? `\n${part}` : `\n\n${part}`;
    }
  });
  return out.trim();
}

/* --------------------------------------------------------------- category */

function guessCategory(categories: Category[], ...hints: string[]): string {
  const hay = hints.join(' ').toLowerCase();
  for (const c of categories) {
    const code = c.code.trim().toLowerCase();
    if (code && new RegExp(`(^|[^a-z])${code}([^a-z]|$)`).test(hay)) return c.code;
  }
  for (const c of categories) {
    const words = c.name
      .toLowerCase()
      .split(/[^a-z]+/)
      .filter((w) => w.length > 3);
    if (words.length && words.some((w) => new RegExp(`\\b${w}`).test(hay))) return c.code;
  }
  return '';
}

/* -------------------------------------------------------------------- API */

export interface RuleBasedResult {
  gen: GeneratedSop;
  /** Images that sat outside the procedure (diagrams, maps...): kept as reference media. */
  attachments: number[];
}

export function sopFromDocumentWithoutAi(doc: ExtractedDocument, fileName: string, categories: Category[]): RuleBasedResult {
  let blocks: Block[];
  if (doc.kind === 'docx' && doc.html) blocks = blocksFromHtml(doc.html);
  else if (doc.kind === 'pdf') {
    const pages = doc.pages ?? [];
    if (!pages.some((p) => p.trim().length > 20)) {
      throw new Error(
        `${fileName} has no readable text (it is probably a scanned PDF). Turn on "Clean up with AI" for this file, or import the Word version instead.`,
      );
    }
    blocks = placePdfImages(blocksFromLines(pages, false), doc);
  } else blocks = blocksFromLines([doc.text], /\.md$/i.test(fileName));

  let p = walk(blocks, false);
  if (!p.steps.some((s) => s.kind === 'step')) p = walk(blocks, true);
  if (!p.steps.some((s) => s.kind === 'step')) {
    // Last resort: every list item or paragraph after the title becomes a step.
    const forced = blocks.filter((b): b is Block & { type: 'li' | 'para' } => (b.type === 'li' || b.type === 'para') && unshout(b.text.replace(/\*\*/g, '').trim()) !== p.title);
    p.steps = forced.map((b) => makeStep(b.text));
  }

  // Drop empty phases (a phase heading followed directly by another phase or nothing).
  const steps = p.steps.filter((s, i, all) => s.kind === 'step' || all[i + 1]?.kind === 'step');

  const purpose = joinMd(p.purpose.length ? p.purpose : p.preamble.filter((t) => !/standard operating procedure/i.test(t)));
  const notes = joinMd(p.purpose.length ? [...p.preamble.filter((t) => !/standard operating procedure/i.test(t)), ...p.notes] : p.notes);
  const title = p.title || fileName.replace(/\.[^.]+$/, '').replace(/[_]+/g, ' ').trim();

  return {
    gen: {
      title,
      purpose,
      scope: joinMd(p.scope),
      responsibilities: joinMd(p.responsibilities),
      safety: dedupe(p.safety),
      tools: dedupe(p.tools),
      notes,
      tags: [],
      steps,
      categoryCode: guessCategory(categories, p.original.number, fileName, title),
      original: p.original,
    },
    attachments: [...new Set(p.attachments)],
  };
}

function dedupe(items: string[]): string[] {
  const seen = new Set<string>();
  return items.filter((t) => {
    const k = t.toLowerCase();
    if (!t || seen.has(k)) return false;
    seen.add(k);
    return true;
  });
}

/** PDFs only say which page an image is on: put it just after the first step that starts on that page. */
function placePdfImages(blocks: Block[], doc: ExtractedDocument): Block[] {
  const byPage = new Map<number, number[]>();
  doc.images.forEach((im, index) => {
    const page = Number(/page (\d+)/.exec(im.label)?.[1] ?? 0);
    byPage.set(page, [...(byPage.get(page) ?? []), index]);
  });
  const out: Block[] = [];
  const placed = new Set<number>();
  blocks.forEach((b, i) => {
    out.push(b);
    const page = b.page ?? 0;
    if (placed.has(page) || !byPage.has(page)) return;
    const lastOnPage = blocks[i + 1]?.page !== page;
    if ((b.type === 'li' && b.depth === 0) || lastOnPage) {
      byPage.get(page)!.forEach((index) => out.push({ type: 'image', index, page }));
      placed.add(page);
    }
  });
  for (const [page, idx] of byPage) if (!placed.has(page)) idx.forEach((index) => out.push({ type: 'image', index }));
  return out;
}
