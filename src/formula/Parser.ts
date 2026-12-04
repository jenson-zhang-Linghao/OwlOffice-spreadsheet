import type { Ast } from "./Ast";
import type { Token } from "./Token";

export class Parser {
  private i = 0;

  constructor(private readonly tokens: Token[]) {}

  parse(): Ast {
    const ast = this.compare();
    this.expect("EOF");
    return ast;
  }

  private compare(): Ast {
    let left = this.concat();
    let op = compareOp(this.peek().type);
    while (op) {
      this.next();
      left = { kind: "binary", op, left, right: this.concat() };
      op = compareOp(this.peek().type);
    }
    return left;
  }

  private concat(): Ast {
    let left = this.expr();
    while (this.peek().type === "AMP") {
      this.next();
      left = { kind: "binary", op: "&", left, right: this.expr() };
    }
    return left;
  }

  private expr(): Ast {
    let left = this.term();
    while (this.peek().type === "PLUS" || this.peek().type === "MINUS") {
      const op = this.next().type === "PLUS" ? "+" : "-";
      left = { kind: "binary", op, left, right: this.term() };
    }
    return left;
  }

  private term(): Ast {
    let left = this.power();
    while (this.peek().type === "MUL" || this.peek().type === "DIV") {
      const op = this.next().type === "MUL" ? "*" : "/";
      left = { kind: "binary", op, left, right: this.power() };
    }
    return left;
  }

  private power(): Ast {
    let left = this.percent();
    while (this.peek().type === "POWER") {
      this.next();
      left = { kind: "binary", op: "^", left, right: this.percent() };
    }
    return left;
  }

  private percent(): Ast {
    let expr = this.unary();
    while (this.peek().type === "PERCENT") {
      this.next();
      expr = { kind: "unary", op: "%", expr };
    }
    return expr;
  }

  private unary(): Ast {
    if (this.peek().type === "MINUS" || this.peek().type === "PLUS") {
      return { kind: "unary", op: this.next().type === "MINUS" ? "-" : "+", expr: this.unary() };
    }
    return this.primary();
  }

  private primary(): Ast {
    const token = this.peek();
    if (token.type === "NUMBER" && this.peekAt(1).type !== "BANG") {
      this.next();
      return { kind: "number", value: Number(token.value) };
    }
    if (token.type === "STRING") {
      this.next();
      return { kind: "string", value: token.value };
    }
    if (token.type === "ERROR") {
      this.next();
      return { kind: "error", value: token.value };
    }
    const sheet = this.trySheetPrefix();
    const location = this.tryRefOrColumnRange(sheet);
    if (location) {
      return location;
    }
    const name = this.peek();
    if (name.type === "NAME") {
      this.next();
      if (this.peek().type !== "LPAREN" || sheet) {
        if (!sheet && (name.value === "TRUE" || name.value === "FALSE")) {
          return { kind: "call", name: name.value, args: [] };
        }
        return { kind: "name", value: name.value, sheet };
      }
      this.expect("LPAREN");
      const args: Ast[] = [];
      if (this.peek().type !== "RPAREN") {
        args.push(this.argument());
        while (this.peek().type === "COMMA") {
          this.next();
          args.push(this.argument());
        }
      }
      this.expect("RPAREN");
      const fn = name.value.replace(/^_XLFN\.(?:_XLWS\.)?/, "");
      if (fn === "ANCHORARRAY" && args.length === 1 && args[0].kind === "ref") return { ...args[0], kind: "spill" };
      return { kind: "call", name: fn, args };
    }
    if (sheet) throw new Error("expected reference after sheet name");
    if (token.type === "LPAREN") {
      this.next();
      const inner = this.compare();
      this.expect("RPAREN");
      return inner;
    }
    throw new Error(`unexpected token ${token.type}`);
  }

  private argument(): Ast {
    return this.peek().type === "COMMA" || this.peek().type === "RPAREN" ? { kind: "missing" } : this.compare();
  }

  private tryRefOrColumnRange(sheet?: string): Ast | undefined {
    if (this.peek().type === "REF") {
      const ref = this.next();
      if (this.peek().type === "HASH") {
        this.next();
        return { kind: "spill", value: ref.value, sheet };
      }
      if (this.peek().type === "COLON") {
        this.next();
        const end = this.expect("REF");
        return { kind: "range", start: ref.value, end: end.value, ...(sheet ? { sheet } : {}) };
      }
      return { kind: "ref", value: ref.value, ...(sheet ? { sheet } : {}) };
    }
    if (this.peek().type === "NAME" && isColumnName(this.peek().value) && this.peekAt(1).type === "COLON") {
      const start = this.next();
      this.next();
      if (this.peek().type !== "NAME" || !isColumnName(this.peek().value)) {
        throw new Error("expected column range end");
      }
      const end = this.next();
      return { kind: "range", start: start.value, end: end.value, ...(sheet ? { sheet } : {}) };
    }
    return undefined;
  }

  private trySheetPrefix(): string | undefined {
    const token = this.peek();
    if (token.type === "SHEET") {
      this.next();
      this.expect("BANG");
      return token.value;
    }
    if ((token.type === "NAME" || token.type === "REF" || token.type === "NUMBER") && this.peekAt(1).type === "BANG") {
      this.next();
      this.next();
      return token.value;
    }
    return undefined;
  }

  private peek(): Token {
    return this.tokens[this.i];
  }

  private peekAt(offset: number): Token {
    return this.tokens[this.i + offset] ?? { type: "EOF", value: "" };
  }

  private next(): Token {
    const token = this.tokens[this.i];
    this.i += 1;
    return token;
  }

  private expect(type: Token["type"]): Token {
    const token = this.next();
    if (token.type !== type) {
      throw new Error(`expected ${type}, got ${token.type}`);
    }
    return token;
  }
}

function isColumnName(value: string): boolean {
  return /^[A-Z]+$/i.test(value);
}

function compareOp(type: Token["type"]): "=" | "<>" | ">" | ">=" | "<" | "<=" | undefined {
  if (type === "EQ") {
    return "=";
  }
  if (type === "NE") {
    return "<>";
  }
  if (type === "GT") {
    return ">";
  }
  if (type === "GE") {
    return ">=";
  }
  if (type === "LT") {
    return "<";
  }
  if (type === "LE") {
    return "<=";
  }
  return undefined;
}
