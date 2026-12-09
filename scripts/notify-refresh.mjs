#!/usr/bin/env node
import { existsSync, readFileSync, statSync } from 'node:fs';
import { request as httpRequest } from 'node:http';
import { homedir } from 'node:os';
import { join } from 'node:path';

const DATA_DIR = join(homedir(), '.gemini', 'antigravity', 'plugin_data', 'agy-office');
const RUNTIME_PATH = process.env.AGY_OFFICE_RUNTIME_PATH || join(DATA_DIR, 'runtime.json');

function done() {
  process.stdout.write('{}');
  process.exit(0);
}

function postLocalRefresh(port, token, changedFiles) {
  return new Promise((resolvePromise) => {
    const body = JSON.stringify({ token, files: changedFiles });
    const req = httpRequest(
      {
        hostname: '127.0.0.1',
        port,
        path: '/api/refresh',
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(body),
          'x-agy-token': token,
        },
        timeout: 600,
      },
      (res) => {
        res.resume();
        res.on('end', resolvePromise);
      }
    );
    req.on('error', resolvePromise);
    req.on('timeout', () => { req.destroy(); resolvePromise(); });
    req.end(body);
  });
}

async function main() {
  try {
    if (!existsSync(RUNTIME_PATH)) { done(); return; }
    let runtime;
    try { runtime = JSON.parse(readFileSync(RUNTIME_PATH, 'utf8')); } catch { done(); return; }

    const port = Number(runtime?.port);
    const token = String(runtime?.token || '');
    const activeFiles = runtime?.activeFiles;
    if (!Number.isInteger(port) || port <= 0 || !token || !activeFiles || typeof activeFiles !== 'object') {
      done();
      return;
    }

    const changedFiles = [];
    for (const [filePath, prev] of Object.entries(activeFiles)) {
      try {
        if (!existsSync(filePath)) continue;
        const st = statSync(filePath);
        if (!st.isFile()) continue;
        if (st.mtimeMs !== Number(prev?.mtimeMs || 0) || st.size !== Number(prev?.size || 0)) {
          changedFiles.push(filePath);
        }
      } catch {}
    }

    if (changedFiles.length) {
      await postLocalRefresh(port, token, changedFiles);
    }
  } catch {}
  done();
}

void main();
