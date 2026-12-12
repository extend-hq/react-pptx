import { editedBlocks, type AgentChatState } from './chat';

export interface EditFollower {
  next(state: AgentChatState): string | undefined;
}

export function createEditFollower(): EditFollower {
  const settled = new Set<string>();
  let begun = false;
  let writing: string | undefined;

  return {
    next(state) {
      let landed: string | undefined;
      // Only the last message can be the turn that is running.
      const last = state.messages.at(-1);
      for (const part of last?.role === 'assistant' ? last.parts : []) {
        if (part.type !== 'tool' || settled.has(part.id)) {
          continue;
        }
        const blocks = editedBlocks(part);
        if (!blocks) {
          continue;
        }
        settled.add(part.id);
        // The latest edit wins. One that left nothing to show, having only
        // removed blocks, does not take the page anywhere.
        if (begun && blocks[0]) {
          landed = blocks[0];
        }
      }
      begun = true;

      const block = state.writing.at(-1)?.blocks.at(-1);
      const next = block && block !== writing ? block : landed;
      writing = block;
      return next;
    },
  };
}
