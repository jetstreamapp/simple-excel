/**
 * OPC part names compare ASCII case-insensitively (ECMA-376 Part 2, 6.2.2.3), so `xl/SharedStrings.xml` answers to a
 * relationship that says `sharedStrings.xml`. Only A-Z fold: a Unicode-aware `toLowerCase` would equate names the
 * standard keeps apart.
 */
export function asciiLowerCase(name: string): string {
  let index = 0;
  while (index < name.length) {
    const code = name.charCodeAt(index);
    if (code >= 0x41 && code <= 0x5a) {
      break;
    }
    index++;
  }
  if (index === name.length) {
    return name;
  }
  let lowered = name.slice(0, index);
  for (; index < name.length; index++) {
    const code = name.charCodeAt(index);
    lowered += code >= 0x41 && code <= 0x5a ? String.fromCharCode(code + 0x20) : name.charAt(index);
  }
  return lowered;
}
