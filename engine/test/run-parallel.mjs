import { spawn } from 'node:child_process';
import { availableParallelism } from 'node:os';
import { join } from 'node:path';

const suites = process.argv.slice(2);
if (suites.length === 0) {
    console.error('Usage: node test/run-parallel.mjs <suite> [<suite> ...]');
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
