// ============================================
// XML Builder - Helper for generating XML strings
// ============================================

export class XmlBuilder {
  private buffer: string[] = [];
  private indentLevel: number = 0;
  private indent: string = "  ";

  // ============================================
  // Element Creation
  // ============================================

  declaration(version: string = "1.0", encoding: string = "UTF-8"): this {
    this.buffer.push(
      `<?xml version="${version}" encoding="${encoding}" standalone="yes"?>`,
    );
    return this;
  }

  openElement(name: string, attrs?: Record<string, string>): this {
    this.buffer.push(this._getIndent() + "<" + name);

    if (attrs) {
      for (const [key, value] of Object.entries(attrs)) {
        this.buffer.push(` ${key}="${this.escapeXml(value)}"`);
      }
    }

    this.buffer.push(">");
    this.indentLevel++;
    return this;
  }

  closeElement(name: string): this {
    this.indentLevel--;
    this.buffer.push(this._getIndent() + `</${name}>`);
    return this;
  }

  selfClosingElement(name: string, attrs?: Record<string, string>): this {
    this.buffer.push(this._getIndent() + "<" + name);

    if (attrs) {
      for (const [key, value] of Object.entries(attrs)) {
        this.buffer.push(` ${key}="${this.escapeXml(value)}"`);
      }
    }

    this.buffer.push("/>");
    return this;
  }

  text(content: string): this {
    this.buffer.push(this._getIndent() + this.escapeXml(content));
    return this;
  }

  rawText(content: string): this {
    this.buffer.push(this._getIndent() + content);
    return this;
  }

  // ============================================
  // Namespace Helpers
  // ============================================

  openElementNS(
    prefix: string,
    name: string,
    namespace: string,
    attrs?: Record<string, string>,
  ): this {
    return this.openElement(`${prefix}:${name}`, {
      ...attrs,
      [`xmlns:${prefix}`]: namespace,
    });
  }

  // ============================================
  // Utility Methods
  // ============================================

  private _getIndent(): string {
    return this.indent.repeat(this.indentLevel);
  }

  escapeXml(str: string): string {
    return str
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  toString(): string {
    return this.buffer.join("\n");
  }

  reset(): this {
    this.buffer = [];
    this.indentLevel = 0;
    return this;
  }

  // ============================================
  // Convenience Methods
  // ============================================

  // For chart namespace (c:)
  c(
    name: string,
    attrs?: Record<string, string>,
    content?: string | (() => void),
  ): this {
    if (content === undefined) {
      return this.selfClosingElement(`c:${name}`, attrs);
    }
    if (typeof content === "string") {
      return this.openElement(`c:${name}`, attrs)
        .text(content)
        .closeElement(`c:${name}`);
    }
    this.openElement(`c:${name}`, attrs);
    content();
    this.closeElement(`c:${name}`);
    return this;
  }

  // For drawing namespace (a:)
  a(
    name: string,
    attrs?: Record<string, string>,
    content?: string | (() => void),
  ): this {
    if (content === undefined) {
      return this.selfClosingElement(`a:${name}`, attrs);
    }
    if (typeof content === "string") {
      return this.openElement(`a:${name}`, attrs)
        .text(content)
        .closeElement(`a:${name}`);
    }
    this.openElement(`a:${name}`, attrs);
    content();
    this.closeElement(`a:${name}`);
    return this;
  }

  // For spreadsheet drawing namespace (xdr:)
  xdr(
    name: string,
    attrs?: Record<string, string>,
    content?: string | (() => void),
  ): this {
    if (content === undefined) {
      return this.selfClosingElement(`xdr:${name}`, attrs);
    }
    if (typeof content === "string") {
      return this.openElement(`xdr:${name}`, attrs)
        .text(content)
        .closeElement(`xdr:${name}`);
    }
    this.openElement(`xdr:${name}`, attrs);
    content();
    this.closeElement(`xdr:${name}`);
    return this;
  }

  // For relationships (no namespace)
  rel(name: string, attrs?: Record<string, string>): this {
    return this.selfClosingElement(name, attrs);
  }
}

// Factory function
export function createXmlBuilder(): XmlBuilder {
  return new XmlBuilder();
}
