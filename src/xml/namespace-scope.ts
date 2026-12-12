import type { XmlTokenizer } from './tokenizer';

const NO_BINDINGS: ReadonlyMap<string, string> = new Map();

/**
 * The namespace bindings in scope while a document is tokenized, so a handler can ask which namespace an element is
 * in. The tokenizer hands over local names only, and a prefix is not an identity: `<sheets xmlns="urn:other">` has
 * the root's (empty) prefix and another namespace, while `<x:workbook xmlns:x="N" xmlns="N">` holds children that are
 * in the root's namespace under another prefix (EC-FOREIGN-NAMESPACE-ELEMENTS).
 *
 * Call `enter` first thing in every `start` callback and `leave` in every `end` callback. An element that declares
 * nothing shares its parent's bindings, so this costs one array push per element.
 */
export class NamespaceScope {
  private readonly frames: ReadonlyMap<string, string>[] = [];

  /** Open the scope of the element whose `start` callback is running and return the namespace URI it is in. */
  enter(tokenizer: XmlTokenizer): string {
    let bindings = this.frames.at(-1) ?? NO_BINDINGS;
    if (tokenizer.namespaceDeclarationCount > 0) {
      const own = new Map(bindings);
      tokenizer.readNamespaceDeclarations(own);
      bindings = own;
    }
    this.frames.push(bindings);
    // An unprefixed element is in the default namespace; no binding at all is "no namespace", the empty string.
    return bindings.get(tokenizer.prefix()) ?? '';
  }

  /** Close the scope of the element whose `end` callback is running. */
  leave(): void {
    this.frames.pop();
  }
}
