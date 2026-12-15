/**
 * Recursive-descent parser: tokens -> AST.
 * Precedence (high -> low): ':' range, ' ' intersect, unary - + @, %, ^, * /, + -, &, comparisons.
 * Like Excel, unary minus binds tighter than ^ (-2^2 = 4) and ^ is left-associative.
 */
import type { FormulaErrorCode, Scalar } from './types';
import { FormulaError } from './types';
import type { RefSpec } from './refs';
import { FormulaSyntaxError, tokenize, type Token } from './tokenizer';

export type BinaryOp = '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<>' | '<' | '>' | '<=' | '>=' | ':' | ' ';
export type UnaryOp = '-' | '+' | '%' | '@';

export type Node =
  | { t: 'num'; v: number }
  | { t: 'str'; v: string }
  | { t: 'bool'; v: boolean }
  | { t: 'err'; v: FormulaErrorCode }
  | { t: 'ref'; ref: RefSpec }
  | { t: 'name'; name: string }
  | { t: 'func'; name: string; args: Node[] }
  | { t: 'un'; op: UnaryOp; a: Node }
  | { t: 'bin'; op: BinaryOp; a: Node; b: Node }
  | { t: 'arr'; v: Scalar[][] }
  | { t: 'union'; items: Node[] }
  | { t: 'missing' };

export { FormulaSyntaxError };

const COMPARE = new Set(['=', '<>', '<', '>', '<=', '>=']);

/** Normalise a function name for registry lookup: upper case, strip _xlfn. / _xlws. / _xll. prefixes. */
export function normalizeFunctionName(name: string): string {
  let up = name.toUpperCase();
  for (;;) {
    if (up.startsWith('_XLFN.')) up = up.slice(6);
    else if (up.startsWith('_XLWS.')) up = up.slice(6);
    else if (up.startsWith('_XLL.')) up = up.slice(5);
    else return up;
  }
}

class Parser {
  private i = 0;
  constructor(private readonly toks: Token[], private readonly src: string) {}

  private peek(): Token | undefined {
    return this.toks[this.i];
  }

  private fail(msg: string): never {
    const t = this.peek();
    throw new FormulaSyntaxError(msg, t ? t.start : this.src.length);
  }

  private isOp(t: Token | undefined, op: string): boolean {
    return t !== undefined && t.type === 'op' && t.text === op;
  }

  parseFormula(): Node {
    if (this.toks.length === 0) this.fail('Empty formula');
    const n = this.expr();
    if (this.i < this.toks.length) this.fail('Unexpected token');
    return n;
  }

  private expr(): Node {
    return this.comparison();
  }

  private comparison(): Node {
    let a = this.concat();
    for (let t = this.peek(); t && t.type === 'op' && COMPARE.has(t.text); t = this.peek()) {
      this.i++;
      a = { t: 'bin', op: t.text as BinaryOp, a, b: this.concat() };
    }
    return a;
  }

  private concat(): Node {
    let a = this.additive();
    while (this.isOp(this.peek(), '&')) {
      this.i++;
      a = { t: 'bin', op: '&', a, b: this.additive() };
    }
    return a;
  }

  private additive(): Node {
    let a = this.multiplicative();
    for (let t = this.peek(); t && t.type === 'op' && (t.text === '+' || t.text === '-'); t = this.peek()) {
      this.i++;
      a = { t: 'bin', op: t.text as BinaryOp, a, b: this.multiplicative() };
    }
    return a;
  }

  private multiplicative(): Node {
    let a = this.power();
    for (let t = this.peek(); t && t.type === 'op' && (t.text === '*' || t.text === '/'); t = this.peek()) {
      this.i++;
      a = { t: 'bin', op: t.text as BinaryOp, a, b: this.power() };
    }
    return a;
  }

  private power(): Node {
    let a = this.percent();
    while (this.isOp(this.peek(), '^')) {
      this.i++;
      a = { t: 'bin', op: '^', a, b: this.percent() };
    }
    return a;
  }

  private percent(): Node {
    let a = this.unary();
    while (this.isOp(this.peek(), '%')) {
      this.i++;
      a = { t: 'un', op: '%', a };
    }
    return a;
  }

  private unary(): Node {
    const t = this.peek();
    if (t && t.type === 'op' && (t.text === '-' || t.text === '+' || t.text === '@')) {
      this.i++;
      return { t: 'un', op: t.text as UnaryOp, a: this.unary() };
    }
    return this.intersect();
  }

  private intersect(): Node {
    let a = this.range();
    for (let t = this.peek(); t && t.space && startsReference(t); t = this.peek()) {
      a = { t: 'bin', op: ' ', a, b: this.range() };
    }
    return a;
  }

  private range(): Node {
    let a = this.primary();
    while (this.isOp(this.peek(), ':')) {
      this.i++;
      a = { t: 'bin', op: ':', a, b: this.primary() };
    }
    return a;
  }

  private primary(): Node {
    const t = this.peek();
    if (!t) this.fail('Unexpected end of formula');
    switch (t.type) {
      case 'num':
        this.i++;
        return { t: 'num', v: t.num ?? 0 };
      case 'str':
        this.i++;
        return { t: 'str', v: t.text };
      case 'bool':
        this.i++;
        return { t: 'bool', v: t.text === 'TRUE' };
      case 'err':
        this.i++;
        return { t: 'err', v: t.text as FormulaErrorCode };
      case 'ref':
        this.i++;
        return { t: 'ref', ref: t.ref as RefSpec };
      case 'name':
        this.i++;
        return { t: 'name', name: t.text };
      case 'func':
        return this.call();
      case 'lparen': {
        this.i++;
        const first = this.expr();
        if (this.peek()?.type === 'comma') {
          const items = [first];
          while (this.peek()?.type === 'comma') {
            this.i++;
            items.push(this.expr());
          }
          this.expect('rparen');
          return { t: 'union', items };
        }
        this.expect('rparen');
        return first;
      }
      case 'lbrace':
        return this.arrayConst();
      default:
        this.fail('Unexpected token ' + t.text);
    }
  }

  private expect(type: Token['type']): void {
    if (this.peek()?.type !== type) this.fail('Expected ' + type);
    this.i++;
  }

  private call(): Node {
    const nameTok = this.toks[this.i++];
    this.expect('lparen');
    const args: Node[] = [];
    if (this.peek()?.type === 'rparen') {
      this.i++;
      return { t: 'func', name: normalizeFunctionName(nameTok.text), args };
    }
    for (;;) {
      const t = this.peek();
      if (t && (t.type === 'comma' || t.type === 'rparen')) args.push({ t: 'missing' });
      else args.push(this.expr());
      const sep = this.peek();
      if (!sep) this.fail('Missing )');
      if (sep.type === 'comma') {
        this.i++;
        continue;
      }
      if (sep.type === 'rparen') {
        this.i++;
        break;
      }
      this.fail('Expected , or )');
    }
    return { t: 'func', name: normalizeFunctionName(nameTok.text), args };
  }

  private arrayConst(): Node {
    this.i++; // {
    const rows: Scalar[][] = [];
    let row: Scalar[] = [];
    for (;;) {
      row.push(this.arrayItem());
      const t = this.peek();
      if (!t) this.fail('Missing }');
      this.i++;
      if (t.type === 'comma') continue;
      if (t.type === 'semi') {
        rows.push(row);
        row = [];
        continue;
      }
      if (t.type === 'rbrace') {
        rows.push(row);
        break;
      }
      this.fail('Unexpected token in array');
    }
    const width = rows[0].length;
    if (rows.some((r) => r.length !== width)) this.fail('Array rows must have equal length');
    return { t: 'arr', v: rows };
  }

  private arrayItem(): Scalar {
    let t = this.peek();
    let neg = false;
    if (t && t.type === 'op' && (t.text === '-' || t.text === '+')) {
      neg = t.text === '-';
      this.i++;
      t = this.peek();
    }
    if (!t) this.fail('Unexpected end in array');
    this.i++;
    switch (t.type) {
      case 'num':
        return neg ? -(t.num ?? 0) : (t.num ?? 0);
      case 'str':
        if (!neg) return t.text;
        break;
      case 'bool':
        if (!neg) return t.text === 'TRUE';
        break;
      case 'err':
        if (!neg) return new FormulaError(t.text as FormulaErrorCode);
        break;
    }
    this.i--;
    return this.fail('Invalid array constant item');
  }
}

function startsReference(t: Token): boolean {
  return t.type === 'ref' || t.type === 'name' || t.type === 'func' || t.type === 'lparen';
}

/** Parse formula text (with or without a leading '='). Throws FormulaSyntaxError. */
export function parseFormula(text: string): Node {
  const src = text.charCodeAt(0) === 61 ? text.slice(1) : text;
  return new Parser(tokenize(src), src).parseFormula();
}
