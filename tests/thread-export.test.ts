import { describe, it, expect, vi } from 'vitest';
import { collectThread } from '../src/thread-export.js';
import type { Email, SearchQuery } from '../src/models/types.js';
import type { EmailProvider } from '../src/providers/provider.js';

type Row = { id: string; subject: string; date: string };

/** Fake mailbox that serves at most `cap` rows a page, like Graph can. */
function mailbox(folders: Record<string, Row[]>, cap = 100, providerType = 'outlook') {
  const search = vi.fn(async (q: SearchQuery) => {
    const from = q.offset ?? 0;
    return (folders[q.folder!] ?? []).slice(from, from + Math.min(q.limit!, cap)) as unknown as Email[];
  });
  const getEmail = vi.fn(async (id: string) =>
    Object.values(folders).flat().find((r) => r.id === id) as unknown as Email);
  return { provider: { providerType, search, getEmail } as unknown as EmailProvider, search, getEmail };
}

const noise = (n: number): Row[] =>
  Array.from({ length: n }, (_, i) => ({ id: `n${i}`, subject: 'Other', date: '2026-12-20T00:00:00Z' }));

describe('collectThread', () => {
  it('finds a message behind more than 200 newer ones, oldest first', async () => {
    const { provider, getEmail } = mailbox({
      inbox: [...noise(350), { id: 'old', subject: 'RE: Metal Printing', date: '2026-12-01T00:00:00Z' }],
      sentitems: [{ id: 'sent', subject: 'Metal printing', date: '2026-12-02T00:00:00Z' }],
    });
    const got = await collectThread(provider, '2026-11-15T00:00:00Z', ['metal printing']);
    expect(got.map((m) => m.id)).toEqual(['old', 'sent']);
    expect(getEmail).toHaveBeenCalledTimes(2);
  });

  it('keeps paging after a short page', async () => {
    const { provider } = mailbox({ inbox: [...noise(60), { id: 'x', subject: 'Metal', date: '2026-12-01' }] }, 25);
    expect((await collectThread(provider, '2026-11-15', ['metal'])).map((m) => m.id)).toEqual(['x']);
  });

  it('treats the subject as plain text, and accepts several', async () => {
    const { provider } = mailbox({ inbox: [
      { id: 'a', subject: 'Quote (rev. 2)', date: '2026-12-01' },
      { id: 'b', subject: 'Quote rev 2', date: '2026-12-02' },
      { id: 'c', subject: 'Printers', date: '2026-12-03' },
    ] });
    const got = await collectThread(provider, '2026-11-15', ['(rev. 2)', 'printers']);
    expect(got.map((m) => m.id)).toEqual(['a', 'c']);
  });

  it.each(['gmail', 'imap', 'icloud'])('refuses %s before reading anything', async (type) => {
    const { provider, search } = mailbox({}, 100, type);
    await expect(collectThread(provider, '2026-11-15', ['x'])).rejects.toThrow('only Outlook');
    expect(search).not.toHaveBeenCalled();
  });
});
