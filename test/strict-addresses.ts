// Reads the value of an address header as RFC 5322 defines it, without groups, comments and the obsolete forms, which
// buildMessage never writes. Encoded words get no special treatment, as a parser splits the list before it decodes them.

const TOKEN = /[ \t]+|("(?:[^"\\]|\\.)*")|([!#$%&'*+\-./0-9=?A-Z^_`a-z{|}~]+)|([<>@,])/y;

/** The addresses in order. Throws on anything the grammar does not allow. */
export function strictAddresses(value: string): string[] {
  const tokens: { kind: "quoted" | "atom" | "special"; text: string }[] = [];
  TOKEN.lastIndex = 0;
  while (TOKEN.lastIndex < value.length) {
    const at = TOKEN.lastIndex;
    const m = TOKEN.exec(value);
    if (!m) throw new Error(`unexpected ${JSON.stringify(value.slice(at, at + 20))} in an address header`);
    if (m[1] !== undefined) tokens.push({ kind: "quoted", text: m[1] });
    else if (m[2] !== undefined) tokens.push({ kind: "atom", text: m[2] });
    else if (m[3] !== undefined) tokens.push({ kind: "special", text: m[3] });
  }
  let next = 0;
  const is = (text: string) => tokens[next]?.kind === "special" && tokens[next].text === text;
  const expectSpecial = (text: string) => {
    if (!is(text)) throw new Error(`expected ${text} at token ${next} of an address header`);
    next++;
  };
  const atom = () => {
    if (tokens[next]?.kind !== "atom") throw new Error(`expected an atom at token ${next} of an address header`);
    return tokens[next++].text;
  };
  const addrSpec = () => {
    const local = atom();
    expectSpecial("@");
    return `${local}@${atom()}`;
  };
  const out: string[] = [];
  for (;;) {
    const bare = tokens[next]?.kind === "atom" && tokens[next + 1]?.text === "@";
    if (bare) out.push(addrSpec());
    else {
      while (tokens[next] && tokens[next].kind !== "special") next++;
      expectSpecial("<");
      out.push(addrSpec());
      expectSpecial(">");
    }
    if (next === tokens.length) return out;
    expectSpecial(",");
  }
}
