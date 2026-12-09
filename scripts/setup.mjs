#!/usr/bin/env node
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const repoRoot = dirname(__dirname);
const daemonDir = join(repoRoot, 'sidecars', 'office_daemon');
const npmCmd = process.platform === 'win32' ? 'npm.cmd' : 'npm';

function runStep(label, args, cwd) {
  console.log(`\n[agy-office setup] ${label}...`);
  const res = spawnSync(npmCmd, args, {
    cwd,
    stdio: 'inherit',
    shell: process.platform === 'win32',
  });
  if (res.error) {
    console.error(`[agy-office setup] Failed to launch ${npmCmd}: ${res.error.message}`);
    process.exit(1);
  }
  if (res.status !== 0) {
    console.error(`[agy-office setup] Step failed with exit code ${res.status}`);
    process.exit(res.status || 1);
  }
}

if (!existsSync(join(daemonDir, 'package.json'))) {
  console.error('[agy-office setup] Missing sidecars/office_daemon/package.json');
  process.exit(1);
}

const majorNode = Number(process.versions.node.split('.')[0] || 0);
if (majorNode < 18) {
  console.error(`[agy-office setup] Node.js >= 18 is required (detected ${process.versions.node}).`);
  process.exit(1);
}

runStep('Installing office_daemon dependencies', ['install', '--no-audit', '--no-fund'], daemonDir);
runStep('Building offline frontend viewer bundle', ['run', 'build:viewer'], daemonDir);

console.log('\n[agy-office setup] Done! Restart Antigravity or reload plugins to activate AGY Office.');
