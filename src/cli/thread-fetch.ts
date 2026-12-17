/**
 * thread-fetch - read-only headless export of full messages for one thread.
 *
 * Searches the inbox and sent items since a date, keeps messages whose subject
 * matches a regex (case-insensitive), fetches each in full, and prints a JSON
 * array to stdout. Nothing is sent, moved, deleted or marked.
 *
 * Usage:
 *   node dist/cli/thread-fetch.js --account <id> --since <iso8601>
 *       --subject-regex <regex> [--limit 200]
 *   node dist/cli/thread-fetch.js --account <id> --download <emailId> <attachmentId> <outPath>
 *
 * Output: [{ id, date, from, to, cc, subject, text, html,
 *            attachments:[{id,filename,contentType,size}] }]
 */
import { writeFileSync } from 'fs';
import { AccountManager } from '../account-manager.js';

const FOLDERS = ['inbox', 'sentitems'];

function argValue(name: string): string | undefined {
  const i = process.argv.indexOf(name);
  return i >= 0 ? process.argv[i + 1] : undefined;
}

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

function fail(msg: string): never {
  process.stderr.write(`thread-fetch: ${msg}\n`);
  process.exit(1);
}

async function main(): Promise<void> {
  const account = argValue('--account') ?? fail('--account <id> is required');
  const mgr = new AccountManager();
  const provider = await mgr.getProvider(account);

  const dlIdx = process.argv.indexOf('--download');
  if (dlIdx >= 0) {
    const [emailId, attachmentId, outPath] = process.argv.slice(dlIdx + 1, dlIdx + 4);
    if (!emailId || !attachmentId || !outPath) {
      fail('--download requires <emailId> <attachmentId> <outPath>');
    }
    const { data, meta } = await provider.getAttachment(emailId, attachmentId);
    writeFileSync(outPath, data);
    process.stdout.write(JSON.stringify({
      saved: outPath,
      filename: meta.filename,
      contentType: meta.contentType,
      size: meta.size,
    }));
    return;
  }

  const since = argValue('--since') ?? fail('--since <iso8601> is required');
  const pattern = argValue('--subject-regex') ?? fail('--subject-regex <regex> is required');
  const limit = parseInt(argValue('--limit') ?? '200', 10);
  let re: RegExp;
  try {
    re = new RegExp(pattern, 'i');
  } catch (e) {
    return fail(`bad --subject-regex: ${String(e)}`);
  }

  const seen = new Set<string>();
  const ids: string[] = [];
  for (const folder of FOLDERS) {
    const hits = await retry(() => provider.search({ folder, since, limit, returnBody: false }));
    for (const h of hits) {
      if (seen.has(h.id) || !re.test(h.subject ?? '')) continue;
      seen.add(h.id);
      ids.push(h.id);
    }
  }
  const out: Array<Record<string, unknown>> = [];
  const CONCURRENCY = 5;
  for (let i = 0; i < ids.length; i += CONCURRENCY) {
    const batch = await Promise.all(
      ids.slice(i, i + CONCURRENCY).map((id) => retry(() => provider.getEmail(id))),
    );
    for (const e of batch) {
      out.push({
        id: e.id,
        date: e.date,
        from: e.from,
        to: e.to ?? [],
        cc: e.cc ?? [],
        subject: e.subject,
        text: e.body?.text ?? '',
        html: e.body?.html ?? '',
        attachments: (e.attachments ?? []).map((a) => ({
          id: a.id,
          filename: a.filename,
          contentType: a.contentType,
          size: a.size,
        })),
      });
    }
  }
  out.sort((a, b) => String(a.date).localeCompare(String(b.date)));
  process.stdout.write(JSON.stringify(out));
}

main().catch((err) => {
  process.stderr.write(`thread-fetch: ${err?.stack ?? String(err)}\n`);
  process.exit(1);
});
