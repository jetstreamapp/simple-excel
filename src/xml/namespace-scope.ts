import { XlsxError } from '../errors';
import type { XmlTokenizer } from './tokenizer';

/**
 * Namespace declarations that may be in scope at once, every open element's counted. Excel's own parts declare about
 * a dozen on the root and almost none below it; a part that stacks more is refused (EC-NAMESPACE-DECLARATION-FLOOD),
 * which is what keeps resolving an element's namespace a short walk however the part is written.
 */
export const MAX_NAMESPACE_BINDINGS: number = 256;

/**
 * The namespace bindings in scope while a document is tokenized, so a handler can ask which namespace an element is
 * in. The tokenizer hands over local names only, and a prefix is not an identity: `<sheets xmlns="urn:other">` has
 * the root's (empty) prefix and another namespace, while `<x:workbook xmlns:x="N" xmlns="N">` holds children that are
 * in the root's namespace under another prefix (EC-FOREIGN-NAMESPACE-ELEMENTS).
 *
 * Call `enter` first thing in every `start` callback and `leave` in every `end` callback. The bindings are one stack
 * shared by every open element, never copied: an element costs a push for each namespace it declares and a walk back
 * over at most `MAX_NAMESPACE_BINDINGS` entries to resolve its prefix.
 */
export class NamespaceScope {
  /** Prefix and URI of every declaration in scope, outermost first; a later entry shadows an earlier one. */
  private readonly prefixes: string[] = [];
  private readonly uris: string[] = [];
  /** How many declarations were in scope when each open element started. */
  private readonly frameStarts: number[] = [];
  /** Scratch for one element's declarations; empty between calls. */
  private readonly declared = new Map<string, string>();

  /** Open the scope of the element whose `start` callback is running and return the namespace URI it is in. */
  enter(tokenizer: XmlTokenizer): string {
    const prefixes = this.prefixes;
    this.frameStarts.push(prefixes.length);
    const declarationCount = tokenizer.namespaceDeclarationCount;
    if (declarationCount > 0) {
      // Checked before any of them is read: one tag can declare tens of thousands.
      if (prefixes.length + declarationCount > MAX_NAMESPACE_BINDINGS) {
        throw new XlsxError(
          'LIMIT_EXCEEDED',
          `This file declares more than ${MAX_NAMESPACE_BINDINGS} XML namespaces on nested elements, which no spreadsheet needs, so it was not read further.`,
          { maxNamespaceBindings: MAX_NAMESPACE_BINDINGS },
        );
      }
      const declared = this.declared;
      tokenizer.readNamespaceDeclarations(declared);
      for (const [prefix, uri] of declared) {
        prefixes.push(prefix);
        this.uris.push(uri);
      }
      declared.clear();
    }
    // An unprefixed element is in the default namespace; no binding at all is "no namespace", the empty string.
    const prefix = tokenizer.prefix();
    for (let i = prefixes.length - 1; i >= 0; i--) {
      if (prefixes[i] === prefix) {
        return this.uris[i] as string;
      }
    }
    return '';
  }

  /** Close the scope of the element whose `end` callback is running. */
  leave(): void {
    const frameStart = this.frameStarts.pop() ?? 0;
    this.prefixes.length = frameStart;
    this.uris.length = frameStart;
  }
}
