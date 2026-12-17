// Compatibility entry point for existing Node.js callers.
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const python = process.env.CUSTOMS_REPORT_PYTHON || 'python3';
const script = fileURLToPath(new URL('./write_report.py', import.meta.url));
const result = spawnSync(python, [script, ...process.argv.slice(2)], { stdio: 'inherit' });
if (result.error) console.error(result.error.message);
process.exitCode = result.status ?? 1;
