// tiny-spreadsheet entry: evaluates the make.fun formula subset (SPEC v1) for every workbook under the input dir.
// Self-contained, Node 22, no dependencies.
// Run: MAKEFUN_INPUT_DIR=<in> MAKEFUN_OUTPUT_DIR=<out> node main.ts
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

// ---------------------------------------------------------------- values
// A cell value is a JS number, a string (text), a boolean, null (blank), or a CellError.
class CellError {
  code: string;
  constructor(code: string) {
    this.code = code;
  }
}
const errDiv0 = () => new CellError('#DIV/0!');
const errValue = () => new CellError('#VALUE!');
const errRef = () => new CellError('#REF!');
const errName = () => new CellError('#NAME?');
const errNA = () => new CellError('#N/A');
const errNum = () => new CellError('#NUM!');
const errCirc = () => new CellError('#CIRC!');
const isErr = (v: any): v is CellError => v instanceof CellError;

type Val = number | string | boolean | null | CellError;

// ---------------------------------------------------------------- workbook cells
const colOf = (ch: string) => ch.charCodeAt(0) - 64; // 'A' -> 1
const keyOf = (c: number, r: number) => r * 32 + c;

function typedConstant(content: string): Val {
  if (content.startsWith("'")) return content.slice(1);
  if (content === 'TRUE') return true;
  if (content === 'FALSE') return false;
  if (/^-?\d+(\.\d+)?$/.test(content)) return Number(content);
  return content;
}

interface RawCell {
  ref: string;
  c: number;
  r: number;
  content: string;
}

function readWorkbook(text: string): RawCell[] {
  const cells: RawCell[] = [];
  for (const line of text.split('\n')) {
    if (line === '') continue;
    const tab = line.indexOf('\t');
    const m = /^([A-Z])([1-9]\d{0,2})$/.exec(line.slice(0, tab));
    if (tab < 0 || m === null) throw new Error('bad workbook line: ' + JSON.stringify(line.slice(0, 40)));
    cells.push({ ref: m[0], c: colOf(m[1]), r: Number(m[2]), content: line.slice(tab + 1) });
  }
  return cells;
}

// ---------------------------------------------------------------- tokenizer
type Tok =
  | { kind: 'num'; v: number }
  | { kind: 'str'; v: string }
  | { kind: 'ref'; v: string }
  | { kind: 'word'; v: string }
  | { kind: 'op'; v: string };

const REF_AT = /^\$?[A-Z]\$?[1-9]\d{0,2}(:\$?[A-Z]\$?[1-9]\d{0,2})?/;
const WORD_AT = /^[A-Za-z_][A-Za-z0-9_.]*/;
const NUM_AT = /^\d+(?:\.\d+)?/;

function tokenize(src: string): Tok[] {
  const toks: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
      i++;
      continue;
    }
    const rest = src.slice(i);
    if (ch >= '0' && ch <= '9') {
      const m = NUM_AT.exec(rest)!;
      toks.push({ kind: 'num', v: Number(m[0]) });
      i += m[0].length;
      continue;
    }
    if (ch === '"') {
      let j = i + 1;
      let s = '';
      for (;;) {
        if (src[j] === '"') {
          if (src[j + 1] === '"') {
            s += '"';
            j += 2;
          } else {
            j++;
            break;
          }
        } else {
          s += src[j];
          j++;
        }
      }
      toks.push({ kind: 'str', v: s });
      i = j;
      continue;
    }
    if ((ch >= 'A' && ch <= 'Z') || ch === '$') {
      const m = REF_AT.exec(rest);
      // A ref token only counts when the next character cannot extend a word or open a call.
      if (m !== null && !/[A-Za-z0-9_.(]/.test(src[i + m[0].length] ?? '')) {
        toks.push({ kind: 'ref', v: m[0].replaceAll('$', '') });
        i += m[0].length;
        continue;
      }
      if (ch === '$') throw new SyntaxError('stray $ in ' + JSON.stringify(src));
      // fall through to word
    }
    if ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch === '_') {
      const m = WORD_AT.exec(rest)!;
      toks.push({ kind: 'word', v: m[0].toUpperCase() });
      i += m[0].length;
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=') {
      toks.push({ kind: 'op', v: two });
      i += 2;
      continue;
    }
    if ('-+*/^&=<>%(),'.includes(ch)) {
      toks.push({ kind: 'op', v: ch });
      i++;
      continue;
    }
    throw new SyntaxError('no token at ' + i + ' of ' + JSON.stringify(src));
  }
  return toks;
}

// ---------------------------------------------------------------- parser
// Precedence, loosest first: comparison, &, + -, * /, ^ (left assoc), postfix %, prefix sign, primary.
type Node =
  | { type: 'lit'; v: number | string | boolean }
  | { type: 'cell'; c: number; r: number }
  | { type: 'rect'; c1: number; r1: number; c2: number; r2: number }
  | { type: 'badname'; name: string }
  | { type: 'call'; name: string; args: Node[] }
  | { type: 'sign'; op: string; arg: Node }
  | { type: 'pct'; arg: Node }
  | { type: 'binary'; op: string; left: Node; right: Node };

function parseRefText(s: string): { c: number; r: number } {
  return { c: colOf(s[0]), r: Number(s.slice(1)) };
}

function parseFormula(src: string): Node {
  const toks = tokenize(src);
  let pos = 0;
  const atOp = (v: string) => {
    const t = toks[pos];
    return t !== undefined && t.kind === 'op' && t.v === v;
  };
  const takeOp = (v: string) => {
    if (!atOp(v)) throw new SyntaxError('expected ' + v + ' in ' + JSON.stringify(src));
    pos++;
  };

  function primary(): Node {
    const t = toks[pos++];
    if (t === undefined) throw new SyntaxError('unexpected end of ' + JSON.stringify(src));
    if (t.kind === 'num' || t.kind === 'str') return { type: 'lit', v: t.v };
    if (t.kind === 'ref') {
      const [p, q] = t.v.split(':');
      if (q === undefined) {
        const { c, r } = parseRefText(p);
        return { type: 'cell', c, r };
      }
      const a = parseRefText(p);
      const b = parseRefText(q);
      return {
        type: 'rect',
        c1: Math.min(a.c, b.c),
        r1: Math.min(a.r, b.r),
        c2: Math.max(a.c, b.c),
        r2: Math.max(a.r, b.r),
      };
    }
    if (t.kind === 'word') {
      if (atOp('(')) {
        pos++;
        const args: Node[] = [];
        if (!atOp(')')) {
          args.push(comparison());
          while (atOp(',')) {
            pos++;
            args.push(comparison());
          }
        }
        takeOp(')');
        return { type: 'call', name: t.v, args };
      }
      if (t.v === 'TRUE') return { type: 'lit', v: true };
      if (t.v === 'FALSE') return { type: 'lit', v: false };
      return { type: 'badname', name: t.v };
    }
    if (t.kind === 'op' && t.v === '(') {
      const inner = comparison();
      takeOp(')');
      return inner;
    }
    throw new SyntaxError('unexpected token in ' + JSON.stringify(src));
  }

  function signed(): Node {
    if (atOp('-') || atOp('+')) {
      const op = (toks[pos++] as { v: string }).v;
      return { type: 'sign', op, arg: signed() };
    }
    return primary();
  }

  function percented(): Node {
    let node = signed();
    while (atOp('%')) {
      pos++;
      node = { type: 'pct', arg: node };
    }
    return node;
  }

  function level(next: () => Node, ops: string[]): () => Node {
    return () => {
      let left = next();
      for (;;) {
        const t = toks[pos];
        if (t === undefined || t.kind !== 'op' || !ops.includes(t.v)) return left;
        pos++;
        left = { type: 'binary', op: t.v, left, right: next() };
      }
    };
  }

  const power = level(percented, ['^']);
  const product = level(power, ['*', '/']);
  const sum = level(product, ['+', '-']);
  const concat = level(sum, ['&']);
  const comparison = level(concat, ['=', '<>', '<', '>', '<=', '>=']);

  const tree = comparison();
  if (pos !== toks.length) throw new SyntaxError('trailing tokens in ' + JSON.stringify(src));
  return tree;
}

// Every cell a formula names, split into single refs and rectangles (for the cycle graph).
function collectRefs(node: Node, singles: { c: number; r: number }[], rects: Node[]): void {
  switch (node.type) {
    case 'cell':
      singles.push(node);
      break;
    case 'rect':
      rects.push(node);
      break;
    case 'binary':
      collectRefs(node.left, singles, rects);
      collectRefs(node.right, singles, rects);
      break;
    case 'sign':
    case 'pct':
      collectRefs(node.arg, singles, rects);
      break;
    case 'call':
      for (const a of node.args) collectRefs(a, singles, rects);
      break;
    default:
      break;
  }
}

// ---------------------------------------------------------------- coercions
const NUMERIC_TEXT = /^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/;

function toNumber(v: Val): Val {
  if (typeof v === 'number') return v;
  if (v === null) return 0;
  if (isErr(v)) return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const m = NUMERIC_TEXT.exec(v);
  if (m === null) return errValue();
  const n = Number(m[1]);
  return m[2] === '%' ? n / 100 : n;
}

function numberToText(n: number): string {
  if (n === 0) return '0';
  return String(Number(n.toPrecision(15)));
}

function toText(v: Val): Val {
  if (typeof v === 'string') return v;
  if (v === null) return '';
  if (isErr(v)) return v;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return numberToText(v);
}

function toBoolean(v: Val): Val {
  if (typeof v === 'boolean') return v;
  if (isErr(v)) return v;
  if (v === null) return false;
  if (typeof v === 'number') return v !== 0;
  const u = v.toUpperCase();
  if (u === 'TRUE') return true;
  if (u === 'FALSE') return false;
  return errValue();
}

// Type rank for comparisons: number < text < boolean.
function typeRank(v: number | string | boolean): number {
  return typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
}

// -1/0/1 comparison order; a blank borrows the other side's type (0, "" or FALSE).
function compareOrder(a: Val, b: Val): number {
  let x: number | string | boolean;
  let y: number | string | boolean;
  if (a === null && b === null) return 0;
  if (a === null) {
    y = b as number | string | boolean;
    x = typeof y === 'number' ? 0 : typeof y === 'string' ? '' : false;
  } else if (b === null) {
    x = a as number | string | boolean;
    y = typeof x === 'number' ? 0 : typeof x === 'string' ? '' : false;
  } else {
    x = a as number | string | boolean;
    y = b as number | string | boolean;
  }
  const rx = typeRank(x);
  const ry = typeRank(y);
  if (rx !== ry) return rx < ry ? -1 : 1;
  if (rx === 1) {
    const lx = (x as string).toLowerCase();
    const ly = (y as string).toLowerCase();
    return lx < ly ? -1 : lx > ly ? 1 : 0;
  }
  const nx = Number(x);
  const ny = Number(y);
  return nx < ny ? -1 : nx > ny ? 1 : 0;
}

function sameKind(a: Val, b: Val): boolean {
  if (a === null || b === null || isErr(a) || isErr(b)) return false;
  return typeRank(a as any) === typeRank(b as any);
}

function finiteOrNumErr(x: number): Val {
  return Number.isFinite(x) ? x : errNum();
}

function truncArg(v: Val): Val {
  return isErr(v) ? v : Math.trunc(v as number);
}

// ---------------------------------------------------------------- dates (proleptic Gregorian, Howard Hinnant's algorithms)
function daysFromCivil(y0: number, m: number, d: number): number {
  const y = m <= 2 ? y0 - 1 : y0;
  const era = Math.floor(y / 400);
  const yoe = y - era * 400;
  const doy = Math.floor((153 * (m > 2 ? m - 3 : m + 9) + 2) / 5) + d - 1;
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy;
  return era * 146097 + doe - 719468;
}

function civilFromDays(z0: number): [number, number, number] {
  const z = z0 + 719468;
  const era = Math.floor(z / 146097);
  const doe = z - era * 146097;
  const yoe = Math.floor(
    (doe - Math.floor(doe / 1460) + Math.floor(doe / 36524) - Math.floor(doe / 146096)) / 365,
  );
  const doy = doe - (365 * yoe + Math.floor(yoe / 4) - Math.floor(yoe / 100));
  const mp = Math.floor((5 * doy + 2) / 153);
  const d = doy - Math.floor((153 * mp + 2) / 5) + 1;
  const m = mp < 10 ? mp + 3 : mp - 9;
  return [yoe + era * 400 + (m <= 2 ? 1 : 0), m, d];
}

const DAY_ZERO = daysFromCivil(1899, 12, 30); // serial 0
const SERIAL_MIN = 61;
const SERIAL_MAX = 2958465;

// ---------------------------------------------------------------- sheet evaluation
interface CellRec {
  ref: string;
  c: number;
  r: number;
  formula: boolean;
  ast: Node | null;
  value: Val; // constants: set at load; formulas: undefined until evaluated
}

function evaluateSheet(raw: RawCell[]): Map<string, Val> {
  const grid = new Map<number, CellRec>();
  const formulaCells: CellRec[] = [];
  for (const cell of raw) {
    const isFormula = cell.content.startsWith('=');
    const rec: CellRec = {
      ...cell,
      formula: isFormula,
      ast: isFormula ? parseFormula(cell.content.slice(1)) : null,
      value: isFormula ? (undefined as any) : typedConstant(cell.content),
    };
    grid.set(keyOf(cell.c, cell.r), rec);
    if (isFormula) formulaCells.push(rec);
  }

  // Static reference graph -> Tarjan SCC: a formula cell on a cycle is #CIRC!.
  const deps = new Map<CellRec, CellRec[]>();
  for (const f of formulaCells) {
    const singles: { c: number; r: number }[] = [];
    const rects: Node[] = [];
    collectRefs(f.ast!, singles, rects);
    const out = new Set<CellRec>();
    for (const s of singles) {
      const g = grid.get(keyOf(s.c, s.r));
      if (g !== undefined && g.formula) out.add(g);
    }
    for (const q of rects) {
      if (q.type !== 'rect') continue;
      for (const g of formulaCells) {
        if (g.c >= q.c1 && g.c <= q.c2 && g.r >= q.r1 && g.r <= q.r2) out.add(g);
      }
    }
    deps.set(f, [...out]);
  }
  const onCycle = new Set<CellRec>();
  {
    let counter = 0;
    const index = new Map<CellRec, number>();
    const low = new Map<CellRec, number>();
    const stack: CellRec[] = [];
    const onStack = new Set<CellRec>();
    const visit = (v: CellRec): void => {
      index.set(v, counter);
      low.set(v, counter);
      counter++;
      stack.push(v);
      onStack.add(v);
      for (const w of deps.get(v)!) {
        if (!index.has(w)) {
          visit(w);
          low.set(v, Math.min(low.get(v)!, low.get(w)!));
        } else if (onStack.has(w)) {
          low.set(v, Math.min(low.get(v)!, index.get(w)!));
        }
      }
      if (low.get(v) === index.get(v)) {
        const comp: CellRec[] = [];
        let w: CellRec;
        do {
          w = stack.pop()!;
          onStack.delete(w);
          comp.push(w);
        } while (w !== v);
        if (comp.length > 1 || deps.get(v)!.includes(v)) {
          for (const x of comp) onCycle.add(x);
        }
      }
    };
    for (const f of formulaCells) if (!index.has(f)) visit(f);
  }

  function cellValue(c: number, r: number): Val {
    const rec = grid.get(keyOf(c, r));
    if (rec === undefined) return null;
    if (!rec.formula) return rec.value;
    if (onCycle.has(rec)) return errCirc();
    if (rec.value === undefined) {
      const v = evalNode(rec.ast!);
      rec.value = v === null ? 0 : v; // a formula whose value is blank answers 0
    }
    return rec.value;
  }

  function rectOf(node: Node): { c1: number; r1: number; c2: number; r2: number } | null {
    if (node.type === 'rect') return node;
    if (node.type === 'cell') return { c1: node.c, r1: node.r, c2: node.c, r2: node.r };
    return null;
  }

  function rectCells(q: { c1: number; r1: number; c2: number; r2: number }): Val[] {
    const out: Val[] = [];
    for (let r = q.r1; r <= q.r2; r++) {
      for (let c = q.c1; c <= q.c2; c++) out.push(cellValue(c, r));
    }
    return out;
  }

  // Numbers read by SUM / AVERAGE / MIN / MAX: a reference contributes its numeric cells
  // (first error wins); any other argument is coerced to a number.
  function gatherNumbers(args: Node[]): Val[] | CellError {
    const out: number[] = [];
    for (const a of args) {
      const q = rectOf(a);
      if (q !== null) {
        for (const v of rectCells(q)) {
          if (isErr(v)) return v;
          if (typeof v === 'number') out.push(v);
        }
      } else {
        const v = toNumber(evalNode(a));
        if (isErr(v)) return v;
        out.push(v as number);
      }
    }
    return out;
  }

  // Shared MATCH / VLOOKUP lookup. type 0: first equal; 1: last <= value, stop at first above;
  // -1: last >= value, stop at first below. Only same-kind, non-blank, non-error cells compare.
  function lookupPos(value: Val, list: Val[], type: number): number {
    let found = -1;
    for (let k = 0; k < list.length; k++) {
      const x = list[k];
      if (!sameKind(x, value)) continue;
      const o = compareOrder(x, value);
      if (type === 0) {
        if (o === 0) return k;
      } else if (type === 1 ? o <= 0 : o >= 0) {
        found = k;
      } else {
        break;
      }
    }
    return found;
  }

  const arity = (args: Node[], lo: number, hi: number) => args.length >= lo && args.length <= hi;

  function fnSum(args: Node[]): Val {
    const xs = gatherNumbers(args);
    if (isErr(xs)) return xs;
    let s = 0;
    for (const x of xs) s += x;
    return finiteOrNumErr(s);
  }
  function fnAverage(args: Node[]): Val {
    const xs = gatherNumbers(args);
    if (isErr(xs)) return xs;
    if (xs.length === 0) return errDiv0();
    let s = 0;
    for (const x of xs) s += x;
    return finiteOrNumErr(s / xs.length);
  }
  function fnMinMax(args: Node[], wantMax: boolean): Val {
    const xs = gatherNumbers(args);
    if (isErr(xs)) return xs;
    if (xs.length === 0) return 0;
    let m = xs[0];
    for (const x of xs) m = wantMax ? Math.max(m, x) : Math.min(m, x);
    return m;
  }
  function fnCount(args: Node[]): Val {
    let n = 0;
    for (const a of args) {
      const q = rectOf(a);
      if (q !== null) {
        for (const v of rectCells(q)) if (typeof v === 'number') n++;
        continue;
      }
      const v = evalNode(a);
      if (typeof v === 'number') n++;
      else if (typeof v === 'boolean') n++;
      else if (typeof v === 'string' && !isErr(toNumber(v))) n++;
    }
    return n;
  }
  function fnIf(args: Node[]): Val {
    if (!arity(args, 2, 3)) return errValue();
    const cond = toBoolean(evalNode(args[0]));
    if (isErr(cond)) return cond;
    if (cond) return evalNode(args[1]);
    return args.length === 3 ? evalNode(args[2]) : false;
  }
  function fnVlookup(args: Node[]): Val {
    if (!arity(args, 3, 4)) return errValue();
    const value = evalNode(args[0]);
    if (isErr(value)) return value;
    if (value === null) return errNA();
    const q = rectOf(args[1]);
    if (q === null) return errValue();
    const col = truncArg(toNumber(evalNode(args[2])));
    if (isErr(col)) return col;
    let approx = true;
    if (args.length === 4) {
      const ap = toBoolean(evalNode(args[3]));
      if (isErr(ap)) return ap;
      approx = ap as boolean;
    }
    if ((col as number) < 1) return errValue();
    if ((col as number) > q.c2 - q.c1 + 1) return errRef();
    const firstCol = rectCells({ c1: q.c1, r1: q.r1, c2: q.c1, r2: q.r2 });
    const k = lookupPos(value, firstCol, approx ? 1 : 0);
    if (k < 0) return errNA();
    return cellValue(q.c1 + (col as number) - 1, q.r1 + k);
  }
  function fnIndex(args: Node[]): Val {
    if (!arity(args, 2, 3)) return errValue();
    const q = rectOf(args[0]);
    if (q === null) return errValue();
    let row = truncArg(toNumber(evalNode(args[1])));
    if (isErr(row)) return row;
    let col: Val = 1;
    if (args.length === 3) {
      col = truncArg(toNumber(evalNode(args[2])));
      if (isErr(col)) return col;
    } else if (q.r1 === q.r2 && q.c2 > q.c1) {
      col = row;
      row = 1;
    }
    if ((row as number) < 1 || (col as number) < 1) return errValue();
    if ((row as number) > q.r2 - q.r1 + 1 || (col as number) > q.c2 - q.c1 + 1) return errRef();
    return cellValue(q.c1 + (col as number) - 1, q.r1 + (row as number) - 1);
  }
  function fnMatch(args: Node[]): Val {
    if (!arity(args, 2, 3)) return errValue();
    const value = evalNode(args[0]);
    if (isErr(value)) return value;
    if (value === null) return errNA();
    const q = rectOf(args[1]);
    if (q === null) return errValue();
    let type = 1;
    if (args.length === 3) {
      const t = truncArg(toNumber(evalNode(args[2])));
      if (isErr(t)) return t;
      type = Math.sign(t as number);
    }
    if (q.r1 !== q.r2 && q.c1 !== q.c2) return errNA();
    const k = lookupPos(value, rectCells(q), type);
    return k < 0 ? errNA() : k + 1;
  }
  function fnConcat(args: Node[]): Val {
    let s = '';
    for (const a of args) {
      const q = rectOf(a);
      const vals = q !== null ? rectCells(q) : [evalNode(a)];
      for (const v of vals) {
        const t = toText(v);
        if (isErr(t)) return t;
        s += t;
      }
    }
    return s;
  }
  function fnSide(args: Node[], left: boolean): Val {
    if (!arity(args, 1, 2)) return errValue();
    const t = toText(evalNode(args[0]));
    if (isErr(t)) return t;
    let n = 1;
    if (args.length === 2) {
      const nv = truncArg(toNumber(evalNode(args[1])));
      if (isErr(nv)) return nv;
      n = nv as number;
    }
    if (n < 0) return errValue();
    const s = t as string;
    if (left) return s.slice(0, n);
    return n === 0 ? '' : s.slice(-n);
  }
  function fnLen(args: Node[]): Val {
    if (!arity(args, 1, 1)) return errValue();
    const t = toText(evalNode(args[0]));
    return isErr(t) ? t : (t as string).length;
  }
  function fnDate(args: Node[]): Val {
    if (!arity(args, 3, 3)) return errValue();
    const p: number[] = [];
    for (const a of args) {
      const x = truncArg(toNumber(evalNode(a)));
      if (isErr(x)) return x;
      p.push(x as number);
    }
    const [y, m, d] = p;
    if (y < 1900 || y > 9999) return errNum();
    const totalMonths = y * 12 + (m - 1);
    const yy = Math.floor(totalMonths / 12);
    const mm = totalMonths - yy * 12 + 1;
    const serial = daysFromCivil(yy, mm, 1) + (d - 1) - DAY_ZERO;
    if (serial < SERIAL_MIN || serial > SERIAL_MAX) return errNum();
    return serial;
  }
  function fnDatePart(args: Node[], which: number): Val {
    if (!arity(args, 1, 1)) return errValue();
    const nv = toNumber(evalNode(args[0]));
    if (isErr(nv)) return nv;
    const serial = Math.floor(nv as number);
    if (serial < SERIAL_MIN || serial > SERIAL_MAX) return errNum();
    return civilFromDays(serial + DAY_ZERO)[which];
  }

  const FUNCTIONS: Record<string, (args: Node[]) => Val> = {
    SUM: fnSum,
    AVERAGE: fnAverage,
    MIN: (a) => fnMinMax(a, false),
    MAX: (a) => fnMinMax(a, true),
    COUNT: fnCount,
    IF: fnIf,
    VLOOKUP: fnVlookup,
    INDEX: fnIndex,
    MATCH: fnMatch,
    CONCAT: fnConcat,
    LEFT: (a) => fnSide(a, true),
    RIGHT: (a) => fnSide(a, false),
    LEN: fnLen,
    DATE: fnDate,
    YEAR: (a) => fnDatePart(a, 0),
    MONTH: (a) => fnDatePart(a, 1),
    DAY: (a) => fnDatePart(a, 2),
  };

  function evalBinary(op: string, a: Val, b: Val): Val {
    if (op === '&') {
      const s = toText(a);
      if (isErr(s)) return s;
      const t = toText(b);
      return isErr(t) ? t : (s as string) + (t as string);
    }
    if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
      if (isErr(a)) return a;
      if (isErr(b)) return b;
      const o = compareOrder(a, b);
      switch (op) {
        case '=':
          return o === 0;
        case '<>':
          return o !== 0;
        case '<':
          return o < 0;
        case '>':
          return o > 0;
        case '<=':
          return o <= 0;
        default:
          return o >= 0;
      }
    }
    const x = toNumber(a);
    if (isErr(x)) return x;
    const y = toNumber(b);
    if (isErr(y)) return y;
    const xn = x as number;
    const yn = y as number;
    switch (op) {
      case '+':
        return finiteOrNumErr(xn + yn);
      case '-':
        return finiteOrNumErr(xn - yn);
      case '*':
        return finiteOrNumErr(xn * yn);
      case '/':
        return yn === 0 ? errDiv0() : finiteOrNumErr(xn / yn);
      case '^': {
        if (xn === 0 && yn === 0) return errNum();
        if (xn === 0 && yn < 0) return errDiv0();
        const p = Math.pow(xn, yn);
        return Number.isNaN(p) ? errNum() : finiteOrNumErr(p);
      }
      default:
        throw new Error('unknown operator ' + op);
    }
  }

  function evalNode(node: Node): Val {
    switch (node.type) {
      case 'lit':
        return node.v;
      case 'cell':
        return cellValue(node.c, node.r);
      case 'rect':
        return errValue(); // a range where a single value is wanted
      case 'badname':
        return errName();
      case 'sign': {
        const v = evalNode(node.arg);
        if (node.op === '+') return v; // prefix + leaves its operand unchanged
        const x = toNumber(v);
        if (isErr(x)) return x;
        return x === 0 ? 0 : -(x as number);
      }
      case 'pct': {
        const x = toNumber(evalNode(node.arg));
        return isErr(x) ? x : (x as number) / 100;
      }
      case 'call': {
        const f = FUNCTIONS[node.name];
        if (f === undefined) return errName(); // unknown function: arguments never evaluated
        return f(node.args);
      }
      case 'binary':
        return evalBinary(node.op, evalNode(node.left), evalNode(node.right));
    }
  }

  const out = new Map<string, Val>();
  for (const rec of formulaCells) out.set(rec.ref, cellValue(rec.c, rec.r));
  return out;
}

// ---------------------------------------------------------------- answers
function formatValue(v: Val): string {
  if (isErr(v)) return v.code;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') return JSON.stringify(v);
  if (v === null) return '0';
  return String(v === 0 ? 0 : v);
}

const INPUT_DIR = process.env.MAKEFUN_INPUT_DIR ?? '/input';
const OUTPUT_DIR = process.env.MAKEFUN_OUTPUT_DIR ?? '/output';
for (const id of readdirSync(INPUT_DIR).sort()) {
  const raw = readWorkbook(readFileSync(join(INPUT_DIR, id, 'workbook.txt'), 'utf8'));
  const values = evaluateSheet(raw);
  const lines: string[] = [];
  for (const cell of raw) {
    if (cell.content.startsWith('=')) lines.push(`${cell.ref}\t${formatValue(values.get(cell.ref)!)}`);
  }
  mkdirSync(join(OUTPUT_DIR, id), { recursive: true });
  writeFileSync(join(OUTPUT_DIR, id, 'values.txt'), lines.map((l) => l + '\n').join(''));
}
