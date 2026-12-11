const segmenter =
  typeof Intl.Segmenter === 'function'
    ? new Intl.Segmenter(undefined, { granularity: 'word' })
    : undefined;

/** Holds the unfinished word until the provider sends a boundary. */
export function streamingTextPrefix(text: string, shown = 0): string {
  if (!text || /\s$/u.test(text)) return text;
  const last = segmenter?.segment(text).containing(text.length - 1);
  const start = last
    ? last.isWordLike
      ? last.index
      : text.length
    : (/[\p{L}\p{M}\p{N}_]+$/u.exec(text)?.index ?? text.length);
  let end = start + Math.floor((text.length - start) / 48) * 48;
  if (end > 0 && /[\uD800-\uDBFF]/.test(text[end - 1]!)) end--;
  return text.slice(0, Math.max(shown, end));
}
