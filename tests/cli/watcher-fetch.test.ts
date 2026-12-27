import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

// Made-up mail only. The provider is a recorder: getEmail and search answer, and any
// other method (send, reply, move, mark, delete...) is recorded and throws.
const h = vi.hoisted(() => ({ calls: [] as string[], getEmail: vi.fn(), search: vi.fn() }));

vi.mock('../../src/account-manager.js', () => ({
  AccountManager: class {
    async getProvider() {
      return new Proxy({}, {
        get(_t, name) {
          if (name === 'then') return undefined; // the proxy is awaited, it is not a promise
          return (...args: unknown[]) => {
            h.calls.push(String(name));
            if (name === 'getEmail') return h.getEmail(...args);
            if (name === 'search') return h.search(...args);
            throw new Error(`unexpected provider call: ${String(name)}`);
          };
        },
      });
    }
  },
}));

const PREVIEW = 'Pat Example placed order #1300. Order summary Cake Toppers $16.00';
const NOTICE = [
  'Pat Example placed order #1300.', 'Order summary', 'Cake Toppers', '$16.00 × 2', '$32.00',
  'Subtotal', '$32.00', 'Shipping', '$0.00', 'Total', '$32.00 USD',
].join('\r\n\r\n');

const email = (text: string | undefined) => ({
  id: 'm1', threadId: 't1', from: { name: 'Store', email: 'store@example.com' },
  subject: 'Order #1300', date: '2026-12-16T14:04:01Z', snippet: PREVIEW,
  hasAttachments: false, attachments: [], body: { text, html: '<p>notice</p>' },
});

const realArgv = process.argv;
let out: string;
let err: string;

/** Runs the command once and resolves with its exit code (0 when it never calls exit). */
async function run(...args: string[]): Promise<number> {
  process.argv = ['node', 'watcher-fetch.js', '--account', 'acct-1', ...args];
  let code = 0;
  let finish!: () => void;
  const done = new Promise<void>((resolve) => { finish = resolve; });
  vi.spyOn(process.stdout, 'write').mockImplementation((s) => { out += String(s); finish(); return true; });
  vi.spyOn(process.stderr, 'write').mockImplementation((s) => { err += String(s); return true; });
  vi.spyOn(process, 'exit').mockImplementation(((c?: number) => {
    code ||= c ?? 0;
    finish();
    throw new Error('exit');
  }) as never);
  vi.resetModules();
  await import('../../src/cli/watcher-fetch.js');
  await done;
  return code;
}

// main()'s own catch calls the mocked exit, whose throw surfaces as an unhandled rejection.
const swallow = (e: unknown) => { if ((e as Error)?.message !== 'exit') throw e; };

beforeEach(() => {
  out = ''; err = ''; h.calls.length = 0; h.getEmail.mockReset(); h.search.mockReset();
  process.on('unhandledRejection', swallow);
});
afterEach(async () => {
  await new Promise((r) => setImmediate(r));
  process.off('unhandledRejection', swallow);
  vi.restoreAllMocks();
  process.argv = realArgv;
});

describe('watcher-fetch --body', () => {
  it('prints one order notice whole, and only reads', async () => {
    h.getEmail.mockResolvedValue(email(NOTICE));
    expect(await run('--body', 'm1')).toBe(0);
    expect(JSON.parse(out)).toEqual({ id: 'm1', text: NOTICE, html: '<p>notice</p>' });
    expect(h.getEmail).toHaveBeenCalledWith('m1');
    expect(h.calls).toEqual(['getEmail']);
  });

  it('does not cut a body that is far longer than the preview', async () => {
    const long = `${NOTICE}\r\n${'line of text '.repeat(20_000)}END`;
    h.getEmail.mockResolvedValue(email(long));
    await run('--body', 'm1');
    expect(JSON.parse(out).text).toBe(long);
    expect(long.length).toBeGreaterThan(PREVIEW.length * 1000);
  });

  it('prints empty text when the message has only HTML', async () => {
    h.getEmail.mockResolvedValue(email(undefined));
    await run('--body', 'm1');
    expect(JSON.parse(out)).toEqual({ id: 'm1', text: '', html: '<p>notice</p>' });
  });

  it('exits 1 with nothing on stdout when the read fails', async () => {
    h.getEmail.mockRejectedValue(new Error('mailbox unavailable'));
    expect(await run('--body', 'm1')).toBe(1);
    expect(out).toBe('');
    expect(err).toContain('mailbox unavailable');
    expect(h.calls).toEqual(['getEmail']);
  });

  it('exits 1 without touching mail when no id is given', async () => {
    expect(await run('--body')).toBe(1);
    expect(out).toBe('');
    expect(h.calls).toEqual([]);
  });
});

describe('watcher-fetch list mode', () => {
  it('still returns the preview and never reads the body', async () => {
    h.search.mockResolvedValue([email(NOTICE)]);
    expect(await run('--since', '2026-12-16T00:00:00Z')).toBe(0);
    expect(JSON.parse(out)[0].preview).toBe(PREVIEW);
    expect(h.calls).toEqual(['search']);
  });
});
