import type { Email } from './models/types.js';
import { ProviderType } from './models/types.js';
import type { EmailProvider } from './providers/provider.js';

const FOLDERS = ['inbox', 'sentitems'];
const PAGE = 100;
const CONCURRENCY = 5;

/** Retry transient Graph/network failures (e.g. a truncated response body). */
async function retry<T>(fn: () => Promise<T>, tries = 3): Promise<T> {
  for (let i = 1; ; i++) {
    try {
      return await fn();
    } catch (e) {
      if (i >= tries) throw e;
      await new Promise((r) => setTimeout(r, 1000 * i));
    }
  }
}

/**
 * The folder names and global message ids used here are Outlook's. On IMAP a
 * Sent id would fetch an unrelated INBOX message, so refuse instead.
 */
export function requireOutlook(provider: EmailProvider): void {
  if (provider.providerType !== ProviderType.Outlook) {
    throw new Error(`only Outlook accounts are supported, this one is ${provider.providerType}`);
  }
}

/**
 * Every inbox and sent message since `since` whose subject contains one of
 * `subjects` (plain text, case-insensitive), in full, oldest first.
 */
export async function collectThread(
  provider: EmailProvider, since: string, subjects: string[],
): Promise<Email[]> {
  requireOutlook(provider);
  const wanted = subjects.map((s) => s.toLowerCase());
  const ids = new Set<string>();
  for (const folder of FOLDERS) {
    // Page until an empty page: a short page is not proof of the end.
    for (let offset = 0; ;) {
      const page = await retry(() => provider.search({ folder, since, limit: PAGE, offset, returnBody: false }));
      if (page.length === 0) break;
      offset += page.length;
      for (const m of page) {
        const subject = (m.subject ?? '').toLowerCase();
        if (wanted.some((w) => subject.includes(w))) ids.add(m.id);
      }
    }
  }
  const all = [...ids];
  const out: Email[] = [];
  for (let i = 0; i < all.length; i += CONCURRENCY) {
    out.push(...await Promise.all(
      all.slice(i, i + CONCURRENCY).map((id) => retry(() => provider.getEmail(id))),
    ));
  }
  return out.sort((a, b) => String(a.date).localeCompare(String(b.date)));
}
