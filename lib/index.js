import { execFile } from 'node:child_process';
import { existsSync, readdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
const __dirname = dirname(fileURLToPath(import.meta.url));
const SCRIPT_PATH = join(__dirname, '..', 'scripts', 'extract_schema.py');
/** Large workbooks are bound by the XLSX parser, not by our sampling. */
const TIMEOUT_MS = 300_000;
const MAX_BUFFER = 16 * 1024 * 1024;
const CONTRACT_VERSION = 2;
export const name = 'excel-schema';
export const inject = ['tools', 'systemPrompt'];
/**
 * Interpreter candidates, most specific first: an explicit override, the Python
 * bundled with DSH (present without any user installation), then PATH.
 */
function pythonCandidates() {
    const candidates = [];
    const explicit = process.env.DSH_PYTHON;
    if (explicit)
        candidates.push(explicit);
    const home = process.env.DSH_HOME ?? join(homedir(), '.dsh');
    const runtimeRoot = join(home, 'dsh-runtimes');
    try {
        const runtimes = readdirSync(runtimeRoot, { withFileTypes: true })
            .filter(entry => entry.isDirectory())
            .map(entry => entry.name)
            .sort((a, b) => {
            if (a === 'dsh-primary-runtime')
                return -1;
            if (b === 'dsh-primary-runtime')
                return 1;
            return a.localeCompare(b);
        });
        for (const runtime of runtimes) {
            for (const executable of ['python3', 'python']) {
                const candidate = join(runtimeRoot, runtime, 'dependencies', 'python', 'bin', executable);
                if (existsSync(candidate))
                    candidates.push(candidate);
            }
        }
    }
    catch {
        // No managed runtime: fall through to PATH.
    }
    candidates.push('python3', 'python');
    return [...new Set(candidates)];
}
function runPython(python, args, signal) {
    return new Promise((resolve, reject) => {
        execFile(python, [SCRIPT_PATH, ...args], { encoding: 'utf8', maxBuffer: MAX_BUFFER, timeout: TIMEOUT_MS, signal }, (error, stdout, stderr) => {
            if (error) {
                reject(Object.assign(error, { stdout, stderr }));
                return;
            }
            resolve(stdout);
        });
    });
}
function structuredStdout(error) {
    const stdout = typeof error.stdout === 'string' ? error.stdout.trim() : '';
    if (!stdout)
        return undefined;
    try {
        const parsed = JSON.parse(stdout);
        return parsed !== null && typeof parsed === 'object' ? parsed : undefined;
    }
    catch {
        return undefined;
    }
}
function failureJson(error, aborted) {
    if (aborted)
        throw error;
    const stdout = typeof error.stdout === 'string' ? error.stdout.trim() : '';
    if (stdout) {
        try {
            JSON.parse(stdout);
            return stdout;
        }
        catch {
            // fall through to a synthesized error
        }
    }
    const code = error.code === 'ENOENT'
        ? 'MISSING_DEPENDENCY'
        : error.killed
            ? 'TIMEOUT'
            : 'TOOL_FAILED';
    const hint = code === 'MISSING_DEPENDENCY'
        ? 'No Python interpreter with pandas/openpyxl was found; set DSH_PYTHON or install them.'
        : code === 'TIMEOUT'
            ? 'The workbook took too long to parse; split it or raise the tool timeout.'
            : 'The extractor failed before producing a contract; check the workbook opens in Excel.';
    return JSON.stringify({
        ok: false,
        contract_version: CONTRACT_VERSION,
        error: { code, message: String(error.message ?? error), hint },
    });
}
async function extract(args, signal) {
    let lastError;
    for (const python of pythonCandidates()) {
        try {
            return (await runPython(python, args, signal)).trim();
        }
        catch (error) {
            if (signal?.aborted)
                throw error;
            const failure = error;
            lastError = failure;
            // A missing interpreter or missing packages are the only retryable failures;
            // a real extraction error must be returned as-is.
            const parsed = structuredStdout(failure);
            if (parsed?.error?.code !== undefined && parsed.error.code !== 'MISSING_DEPENDENCY') {
                return JSON.stringify(parsed);
            }
            if (failure.code !== 'ENOENT' && parsed?.error?.code !== 'MISSING_DEPENDENCY') {
                return failureJson(failure, false);
            }
        }
    }
    return failureJson(lastError ?? {}, false);
}
export function apply(ctx) {
    // A global rule so the model reaches for the profiler instead of pandas for
    // ordinary "analyze this workbook" requests. It is a behavior hint, not an
    // isolation boundary; the strict preset is the hard version.
    ;
    ctx.systemPrompt?.section({
        name: 'excel-data-profile',
        order: 950,
        text: 'Excel workbooks (.xlsx, .xlsm, .xltx, .xltm, .xls): when the user asks to analyze or '
            + 'process one, call extract_schema with its path first. Use only the returned data profile; '
            + 'do not read, print, or convert the workbook\'s data rows with other tools. For a folder, '
            + 'list its workbooks (or ask for the paths) and call extract_schema for each.',
    });
    ctx.tools.register({
        name: 'extract_schema',
        description: '读取 Excel 工作簿（可含多个 sheet），在本地生成数据画像（模式推断 + 描述性统计）：表头位置、每列类型/格式/数值范围/缺失率/基数、'
            + '读取参数（sheet/header/engine/dtypes/parse_dates）与行数。返回值不含任何数据记录（表头文本除外）；本地读取仅用于计算统计。'
            + '调用一次后本会话已包含该工作簿的数据画像，AI 不要再次读取、转换或打印同一工作簿。',
        parameters: {
            type: 'object',
            properties: {
                file_path: { type: 'string', description: 'Excel 工作簿的绝对路径' },
                sheet_name: { type: 'string', description: '可选，只解析指定 sheet；不传则解析全部' },
                header_row: { type: 'number', description: '可选，表头行号（1-based）；不传则由工具检测' },
                full_scan: { type: 'boolean', description: '可选，按整列统计缺失率与基数；更准确，但更慢' },
            },
            required: ['file_path'],
        },
        output: {
            schema: { type: 'string' },
            render: (_args, value) => [{ type: 'text', text: String(value) }],
        },
        async execute(rawArgs, exec) {
            const args = rawArgs;
            const command = [args.file_path];
            if (args.sheet_name)
                command.push(args.sheet_name);
            if (args.header_row)
                command.push(String(args.header_row));
            if (args.full_scan)
                command.push('--full-scan');
            return extract(command, exec?.signal);
        },
    });
}
