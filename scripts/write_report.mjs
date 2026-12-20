// Compatibility entry point for existing Node.js callers.
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

function findPython() {
  const override = process.env.CUSTOMS_REPORT_PYTHON;
  if (override?.trim()) return [override, []];
  const candidates = process.platform === 'win32'
    ? [['python', []], ['py', ['-3']], ['python3', []]]
    : [['python3', []], ['python', []]];
  const probe = 'import sys; raise SystemExit(0 if sys.version_info >= (3, 9) else 1)';
  return candidates.find(([cmd, prefix]) => {
    const { status, error } = spawnSync(cmd, [...prefix, '-c', probe], { stdio: 'ignore' });
    return status === 0 && !error;
  });
}

const interpreter = findPython();
if (!interpreter) {
  console.error('未找到可用的 Python 3.9+，请先安装 Python 或设置环境变量 CUSTOMS_REPORT_PYTHON。');
  process.exit(1);
}
const [python, prefix] = interpreter;
const script = fileURLToPath(new URL('./write_report.py', import.meta.url));
const result = spawnSync(python, [...prefix, '-B', script, ...process.argv.slice(2)], { stdio: 'inherit' });
if (result.error) console.error(result.error.message);
process.exitCode = result.status ?? 1;
