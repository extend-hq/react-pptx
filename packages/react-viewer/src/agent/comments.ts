import { strToU8 } from 'fflate/browser';
import { DeckXml, add, attrs, kids } from './deck-xml';
import { PRESENTATION, related, relationships, targetOf } from './slide-order';
import type { PptxNativeOp } from './native-ops';
import { locateQuote, textValue } from './ops';

export function addComment(d: DeckXml, op: Extract<PptxNativeOp, { op: 'addComment' }>) {
  const target = d.entries.get(op.block)!;
  const text = textValue(op.text),
    author = textValue(op.author ?? 'Assistant').trim();
  if (!text.trim() || !author) throw new Error('Supply a comment and author.');
  if (op.find !== undefined) locateQuote(target.block.text, op.find, op.occurrence);
  const main = targetOf('', related(d.inspect('_rels/.rels'), 'officeDocument'));
  const root = main.slice(0, main.lastIndexOf('/') + 1);
  if (
    relationships(d.rels()).some(
      (r) => r.getAttribute('Type')?.endsWith('/comments') && !related(d.rels(), 'comments'),
    )
  )
    throw new Error('Unsupported modern comment thread.');
  const part = (from: string, type: string, name: string, tag: string) => {
    const rel = related(d.rels(from), type);
    if (rel) return d.read(targetOf(from, rel)).documentElement!;
    const path = d.create(
      root + name,
      '.xml',
      'application/vnd.openxmlformats-officedocument.presentationml.' + type + '+xml',
      strToU8('<p:' + tag + ' xmlns:p="' + PRESENTATION + '"/>'),
    );
    d.link(type, path, from);
    return d.read(path).documentElement!;
  };
  const authors = part(main, 'commentAuthors', 'commentAuthors', 'cmAuthorLst');
  const comments = part(d.part, 'comments', 'comments/comment', 'cmLst');
  const people = kids(authors, 'cmAuthor');
  let person = people.find((el) => el.getAttribute('name') === author);
  if (!person) {
    const id = people.reduce((n, e) => Math.max(n, Number(e.getAttribute('id')) + 1), 0);
    person = add(authors, 'p:cmAuthor', {
      id,
      name: author,
      initials: author
        .split(/\s+/)
        .map((w) => Array.from(w)[0])
        .slice(0, 3)
        .join(''),
      lastIdx: 0,
      clrIdx: id % 8,
    });
  }
  const idx = Number(person.getAttribute('lastIdx') ?? 0) + 1;
  attrs(person, { lastIdx: idx });
  const entry = add(comments, 'p:cm', {
    authorId: person.getAttribute('id')!,
    dt: new Date().toISOString(),
    idx,
  });
  const b = target.node?.transform;
  add(entry, 'p:pos', {
    x: Math.round(((b?.x ?? 0) * 8) / 12700),
    y: Math.round(((b?.y ?? 0) * 8) / 12700),
  });
  add(entry, 'p:text').textContent = text;
  d.report(text, op.find ?? target.block.text);
}
