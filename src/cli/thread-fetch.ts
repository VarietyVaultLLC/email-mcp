/**
 * thread-fetch - read-only headless export of full messages for one thread.
 *
 * Reads every inbox and sent message since a date, keeps those whose subject
 * contains the given text (case-insensitive), fetches each in full, and prints
 * a JSON array to stdout. Nothing is sent, moved, deleted or marked. Outlook
 * accounts only.
 *
 * Usage:
 *   node dist/cli/thread-fetch.js --account <id> --since <iso8601>
 *       --subject <text> [--subject <text> ...]
 *   node dist/cli/thread-fetch.js --account <id> --download <emailId> <attachmentId> <outPath>
 *
 * Output: [{ id, date, from, to, cc, subject, text, html,
 *            attachments:[{id,filename,contentType,size}] }]
 */
import { writeFileSync } from 'fs';
import { AccountManager } from '../account-manager.js';
import { collectThread, requireOutlook } from '../thread-export.js';

function argValues(name: string): string[] {
  return process.argv.flatMap((a, i) => (a === name && process.argv[i + 1] ? [process.argv[i + 1]] : []));
}

function fail(msg: string): never {
  process.stderr.write(`thread-fetch: ${msg}\n`);
  process.exit(1);
}

async function main(): Promise<void> {
  const account = argValues('--account')[0] ?? fail('--account <id> is required');
  const mgr = new AccountManager();
  const provider = await mgr.getProvider(account);

  const dlIdx = process.argv.indexOf('--download');
  if (dlIdx >= 0) {
    const [emailId, attachmentId, outPath] = process.argv.slice(dlIdx + 1, dlIdx + 4);
    if (!emailId || !attachmentId || !outPath) {
      fail('--download requires <emailId> <attachmentId> <outPath>');
    }
    requireOutlook(provider);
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

  const since = argValues('--since')[0] ?? fail('--since <iso8601> is required');
  const subjects = argValues('--subject');
  if (subjects.length === 0) fail('--subject <text> is required');

  const messages = await collectThread(provider, since, subjects);
  process.stdout.write(JSON.stringify(messages.map((e) => ({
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
  }))));
}

main().catch((err) => {
  process.stderr.write(`thread-fetch: ${err?.stack ?? String(err)}\n`);
  process.exit(1);
});
