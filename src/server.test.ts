import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { expect, it, vi } from 'vitest';
import { createServer } from './server.js';

vi.mock('./auth/session-store.js', async importOriginal => ({
  ...await importOriginal<typeof import('./auth/session-store.js')>(),
  readSessionState: () => ({
    cookies: [
      { domain: '.teams.microsoft.com', name: 'skypetoken_asm', value: 'skype-token' },
      { domain: '.teams.microsoft.com', name: 'authtoken', value: 'header.eyJvaWQiOiJ1c2VyIn0.signature' },
    ],
    origins: [{ origin: 'https://teams.microsoft.com', localStorage: [{
      name: 'chatsvcagg.teams.microsoft.com',
      value: JSON.stringify({ secret: 'expired-csa-token', expiresOn: '1' }),
    }] }],
  }),
}));
vi.mock('./browser/context.js', () => ({
  createBrowserContext: async () => { throw new Error('Browser unavailable'); },
}));

it('returns the tool, HTTP refresh and browser errors to the MCP client', async () => {
  const server = await createServer();
  const client = new Client({ name: 'test', version: '1' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  vi.stubGlobal('fetch', vi.fn().mockRejectedValue(new Error('Unexpected network request')));
  try {
    await server.connect(serverTransport);
    await client.connect(clientTransport);
    const response = await client.callTool({ name: 'teams_get_favorites', arguments: {} });
    expect(response.isError).toBe(true);
    const [content] = response.content as Array<{ text: string }>;
    const failure = JSON.parse(content.text);
    expect(failure.errorCode).toBe('AUTH_REQUIRED');
    expect(failure.error).toContain('CSA token required for favourites is missing or expired');
    expect(failure.error).toContain('refreshToken: false');
    expect(failure.error).toContain('Browser unavailable');
    expect(content.text).not.toContain('forceNew');
  } finally {
    vi.unstubAllGlobals();
    await client.close();
    await server.close();
  }
});

it('returns a pasted image to the MCP client as image content', async () => {
  const server = await createServer();
  const client = new Client({ name: 'test', version: '1' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  const jpeg = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0xff, 0xd9]);
  const fetchMock = vi.fn().mockResolvedValue(new Response(jpeg, { status: 200, headers: { 'Content-Type': 'image/jpeg' } }));
  vi.stubGlobal('fetch', fetchMock);
  try {
    await server.connect(serverTransport);
    await client.connect(clientTransport);
    const response = await client.callTool({
      name: 'teams_get_image',
      arguments: { url: 'https://eu-api.asm.skype.com/v1/objects/0-neu-d7-aff05daf/views/imgo' },
    });
    expect(response.isError).toBeFalsy();
    const content = response.content as Array<{ type: string; text?: string; data?: string; mimeType?: string }>;
    const image = content.find(part => part.type === 'image');
    expect(image?.mimeType).toBe('image/jpeg');
    expect(Buffer.from(image!.data!, 'base64')).toEqual(Buffer.from(jpeg));
    const meta = JSON.parse(content.find(part => part.type === 'text')!.text!);
    expect(meta).toMatchObject({ success: true, id: '0-neu-d7-aff05daf', mimeType: 'image/jpeg', sizeBytes: jpeg.length });
    expect(meta.data).toBeUndefined();
    expect(fetchMock.mock.calls[0][1].headers.Authorization).toBe('skype_token skype-token');
  } finally {
    vi.unstubAllGlobals();
    await client.close();
    await server.close();
  }
});
