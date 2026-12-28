import { spawn } from 'node:child_process';
import { readdirSync } from 'node:fs';
import { availableParallelism } from 'node:os';
import { join } from 'node:path';

const SERIAL_RATIO_SUITES = new Set(['pass-cost', 'edit-reuse', 'index-reuse', 'project-size']);
const NON_SUITE_FILES = new Set(['harness.mjs', 'run-parallel.mjs']);

function discoverParallelSuites() {
    return readdirSync('test')
        .filter((name) => name.endsWith('.mjs') && !NON_SUITE_FILES.has(name))
        .map((name) => name.slice(0, -4))
        .filter((suite) => !SERIAL_RATIO_SUITES.has(suite))
        .sort();
}

const rawArgs = process.argv.slice(2);
const suites = rawArgs.length === 1 && rawArgs[0] === '--all' ? discoverParallelSuites() : rawArgs;
if (suites.length === 0) {
    console.error('Usage: node test/run-parallel.mjs --all | <suite> [<suite> ...]');
    process.exit(2);
}

const concurrency = Math.max(1, Math.min(4, availableParallelism()));
const queue = [...suites];
const failures = [];

function runSuite(suite) {
    return new Promise((resolve) => {
        const started = Date.now();
        const child = spawn(process.execPath, [join('test', `${suite}.mjs`)], {
            stdio: ['ignore', 'pipe', 'pipe'],
        });

        let output = '';
        child.stdout.on('data', (chunk) => {
            output += chunk;
        });
        child.stderr.on('data', (chunk) => {
            output += chunk;
        });

        child.on('error', (err) => {
            const elapsed = ((Date.now() - started) / 1000).toFixed(1);
            console.error(`FAIL ${suite} (${elapsed}s): ${err.message}`);
            failures.push(suite);
            resolve();
        });

        child.on('close', (code) => {
            const elapsed = ((Date.now() - started) / 1000).toFixed(1);
            if (code === 0) {
                console.log(`PASS ${suite} (${elapsed}s)`);
            } else {
                console.error(`FAIL ${suite} (exit ${code}, ${elapsed}s)\n${output}`);
                failures.push(suite);
            }
            resolve();
        });
    });
}

async function worker() {
    while (queue.length > 0) {
        const next = queue.shift();
        if (next) {
            await runSuite(next);
        }
    }
}

await Promise.all(Array.from({ length: Math.min(concurrency, suites.length) }, () => worker()));

if (failures.length > 0) {
    console.error(`Engine suite(s) failed: ${failures.join(', ')}`);
    process.exit(1);
}
