import { describe, it, expect, vi } from 'vitest';
import { ok } from '../types/result.js';
import { getMessage, getSavedMessages, getFollowedThreads } from '../api/chatsvc-api.js';
import { getMessageTool, getSavedMessagesTool, getFollowedThreadsTool } from './message-tools.js';

vi.mock('../api/chatsvc-api.js', () => ({
  getMessage: vi.fn(),
  getSavedMessages: vi.fn(),
  getFollowedThreads: vi.fn(),
}));

const images = [{ url: 'https://eu-api.asm.skype.com/v1/objects/0-neu-d7-a1/views/imgo', id: '0-neu-d7-a1', width: 1412, height: 800 }];
const base = { content: '[image 1] look', contentType: 'RichText/Html', sender: { mri: '8:orgid:a' }, timestamp: '2026-12-08T13:04:01Z', images };

describe('pasted images in message tool output', () => {
  it('teams_get_message returns the images behind its [image N] markers', async () => {
    vi.mocked(getMessage).mockResolvedValue(ok({ ...base, id: '1', conversationId: '19:x@thread.v2' }));

    const result = await getMessageTool.handler({ conversationId: '19:x@thread.v2', messageId: '1' });

    expect(result.success && result.data.images).toEqual(images);
  });

  it('teams_get_saved_messages returns each message\'s images', async () => {
    vi.mocked(getSavedMessages).mockResolvedValue(ok({ messages: [{ ...base, id: '2', sourceConversationId: '19:x@thread.v2' }] }));

    const result = await getSavedMessagesTool.handler({ limit: 10 });

    expect(result.success && (result.data.messages as Array<{ images?: unknown }>)[0].images).toEqual(images);
  });

  it('teams_get_followed_threads returns each post\'s images', async () => {
    vi.mocked(getFollowedThreads).mockResolvedValue(ok({ threads: [{ ...base, id: '3', sourceConversationId: '19:x@thread.v2' }] }));

    const result = await getFollowedThreadsTool.handler({ limit: 10 });

    expect(result.success && (result.data.threads as Array<{ images?: unknown }>)[0].images).toEqual(images);
  });
});
