import { fork } from 'node:child_process';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';

const MAX_CONVERSIONS = 2;
const CONVERSION_TIMEOUT = 20000;
const MAX_WORKER_RSS = 512 * 1024 * 1024;
let running = 0;

export async function convertInWorker(data) {
  if (running >= MAX_CONVERSIONS) throw Object.assign(new Error('conversion service is busy; try again shortly'), { status: 503 });
  const worker = fork(fileURLToPath(new URL('./conversion-worker.js', import.meta.url)), [], {
    serialization: 'advanced',
    execArgv: ['--max-old-space-size=192', '--stack-size=4096'],
    stdio: ['ignore', 'ignore', 'ignore', 'ipc'],
  });
  const closed = new Promise((resolve) => worker.once('close', resolve));
  running++;
  let timer, monitor;
  try {
    return await new Promise((resolve, reject) => {
      timer = setTimeout(() => reject(Object.assign(new Error('document conversion exceeded the time limit'), { status: 422 })), CONVERSION_TIMEOUT);
      if (process.platform === 'linux') {
        monitor = setInterval(async () => {
          try {
            const status = await readFile(`/proc/${worker.pid}/status`, 'utf8');
            const rss = /^VmRSS:\s+(\d+)\s+kB/m.exec(status);
            if (rss && Number(rss[1]) * 1024 > MAX_WORKER_RSS) reject(Object.assign(new Error('document conversion exceeded the memory limit'), { status: 422 }));
          } catch { /* The worker may already have exited. */ }
        }, 250);
      }
      worker.once('message', ({ result, error }) => {
        if (error) reject(Object.assign(new Error(error.message), { status: error.status }));
        else resolve(result);
      });
      worker.once('error', reject);
      worker.once('exit', () => reject(Object.assign(new Error('document conversion stopped'), { status: 422 })));
      worker.send(data, (err) => { if (err) reject(err); });
    });
  } finally {
    clearTimeout(timer);
    clearInterval(monitor);
    if (worker.exitCode === null && worker.signalCode === null && worker.pid) worker.kill('SIGKILL');
    await closed;
    running--;
  }
}
