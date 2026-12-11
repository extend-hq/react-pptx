import type { PresentationDocument } from '@extend-ai/react-pptx-model';
import type { PptxApplyResult, PptxOpError } from './ops';
import { indexPptxBlocks } from './read';
import { errorResult, textResult } from './tool';

const clip = (value: string) => (value.length > 400 ? value.slice(0, 399) + '…' : value);
export function refusalReport(error: PptxOpError, model: PresentationDocument) {
  const current = error.block && indexPptxBlocks(model).get(error.block);
  if (error.code !== 'quote_mismatch' || !current) return error;
  return {
    ...error,
    message: error.message + ' Current text is ' + JSON.stringify(clip(current.block.text)) + '.',
  };
}
export function editReport(
  outcome: PptxApplyResult,
  model: PresentationDocument,
  proposed: boolean,
) {
  const { results, changes, revision } = outcome;
  const refused = outcome.refused.map((error) => refusalReport(error, model));
  const net = new Map<
    string,
    { block: string; change: 'created' | 'changed' | 'removed'; preview: string }
  >();
  const lines: string[] = [];
  let i = 0;
  for (const result of results) {
    if (!result.blocks.length) {
      lines.push('Edit ' + (result.index + 1) + ' made no change.');
      continue;
    }
    const change = changes[i++]!;
    for (const action of ['changed', 'created', 'removed'] as const)
      for (const block of result[action]) {
        const previous = net.get(block);
        if (action === 'removed' && previous?.change === 'created') net.delete(block);
        else
          net.set(block, {
            block,
            change: previous?.change === 'created' ? 'created' : action,
            preview: change.label,
          });
      }
  }
  const touched = [...net.values()];
  const metadata = {
    revision,
    proposed: proposed && changes.length > 0,
    applied: !proposed && changes.length > 0,
    changes: changes.length,
    results,
    touched,
    refused,
  };
  for (const error of refused)
    lines.push('Edit ' + (error.index + 1) + ' was refused. ' + error.message);
  if (!results.length && refused.length)
    return errorResult(['No edits were made.', ...lines].join('\n'), metadata);
  const blocks = indexPptxBlocks(model);
  for (const { block, change, preview } of touched.slice(0, 20)) {
    const target = blocks.get(block)?.block;
    const value =
      change === 'removed'
        ? 'removed'
        : target
          ? 'slide ' + target.slide + ' · ' + target.kind + ' · ' + clip(target.text)
          : '';
    lines.push('[' + block + '] ' + preview + ' · ' + value);
  }
  if (touched.length > 20)
    lines.push('Read again for the remaining ' + (touched.length - 20) + ' targets.');
  const count = results.length + refused.length;
  const status = changes.length
    ? (proposed ? 'Proposed' : 'Applied') +
      ' ' +
      changes.length +
      ' of ' +
      count +
      ' edit' +
      (count === 1 ? '' : 's') +
      '.'
    : 'Nothing changed.';
  if (metadata.proposed)
    lines.push(
      'Pending user review. The presentation is unchanged until the user accepts these edits.',
    );
  return textResult(
    [status + (proposed ? ' Draft revision ' : ' Revision ') + revision + '.', ...lines].join('\n'),
    metadata,
  );
}
