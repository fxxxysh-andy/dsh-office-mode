/**
 * 引擎工具箱：单位换算、文本宽度估算、数据规范化、文件环境。
 *
 * 三种格式共用这里的换算与度量。文本宽度估算是「排版反馈」的基础：
 * 它让生成结果在写盘前就能报出「这段文字大概会溢出」，而不是等用户打开文件才发现。
 *
 * @module dsh-office-mode/engine/kit
 */
import { copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, realpathSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { basename, dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path';

export const EMU_PER_PT = 12700;
export const EMU_PER_INCH = 914400;
export const EMU_PER_CM = 360000;
export const TWIPS_PER_PT = 20;
export const TWIPS_PER_CM = 567;
export const PT_PER_CM = 28.3464567;
export const PT_PER_INCH = 72;

export const cm = (value) => Math.round(value * TWIPS_PER_CM);
export const cmToEmu = (value) => Math.round(value * EMU_PER_CM);
export const ptToEmu = (value) => Math.round(value * EMU_PER_PT);
export const inchToEmu = (value) => Math.round(value * EMU_PER_INCH);
export const ptToTwips = (value) => Math.round(value * TWIPS_PER_PT);
export const ptToHalfPoints = (value) => Math.round(value * 2);

/** 字符宽度权重（相对字号）。中日韩全角按 1 个 em，西文按字面宽度近似。 */
const NARROW = new Set('iljI.,;:!\'|`[](){}'.split(''));
const WIDE = new Set('mwMW@%'.split(''));

const CJK = /[\u1100-\u115F\u2E80-\u303E\u3041-\u33FF\u3400-\u4DBF\u4E00-\u9FFF\uA000-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFF60\uFFE0-\uFFE6]/;

/** 估算一段文本占多少个 em（全角字符 1.0）。 */
export function estimateEm(text) {
    let total = 0;
    for (const ch of String(text ?? '')) {
        if (ch === '\n') continue;
        if (CJK.test(ch)) total += 1;
        else if (ch === ' ') total += 0.28;
        else if (ch === '\t') total += 1.1;
        else if (NARROW.has(ch)) total += 0.28;
        else if (WIDE.has(ch)) total += 0.9;
        else if (ch >= 'A' && ch <= 'Z') total += 0.66;
        else if (ch >= '0' && ch <= '9') total += 0.56;
        else total += 0.54;
    }
    return total;
}

/** 估算文本宽度（磅）。 */
export function textWidthPt(text, sizePt) {
    return estimateEm(text) * (Number(sizePt) || 11);
}

/**
 * 按宽度折行（贪心，正确处理中文逐字断行与西文按词断行）。
 * @returns {string[]}
 */
export function wrapText(text, maxWidthPt, sizePt) {
    const size = Number(sizePt) || 11;
    const limit = Math.max(size * 0.6, Number(maxWidthPt) || 0);
    const out = [];
    for (const rawLine of String(text ?? '').split('\n')) {
        if (rawLine === '') {
            out.push('');
            continue;
        }
        let line = '';
        let width = 0;
        const tokens = rawLine.match(/[A-Za-z0-9@%._#+\-/]+|\s+|[^\s]/g) ?? [];
        for (const token of tokens) {
            const tokenWidth = estimateEm(token) * size;
            if (width + tokenWidth > limit && line.trim() !== '') {
                out.push(line.replace(/\s+$/, ''));
                line = token.trimStart();
                width = estimateEm(line) * size;
            } else {
                line += token;
                width += tokenWidth;
            }
        }
        out.push(line.replace(/\s+$/, ''));
    }
    return out;
}

/** 估算折行后的行数。 */
export function estimateLines(text, maxWidthPt, sizePt) {
    return wrapText(text, maxWidthPt, sizePt).length;
}

export function asString(value, fallback = '') {
    if (typeof value === 'string') return value;
    if (typeof value === 'number' || typeof value === 'boolean') return String(value);
    return fallback;
}

export function asNumber(value, fallback = 0) {
    const n = typeof value === 'number' ? value : Number.parseFloat(String(value));
    return Number.isFinite(n) ? n : fallback;
}

export function asBool(value, fallback = false) {
    return typeof value === 'boolean' ? value : fallback;
}

export function asArray(value) {
    return Array.isArray(value) ? value : [];
}

export function clampNumber(value, min, max, fallback) {
    const n = asNumber(value, Number.NaN);
    if (!Number.isFinite(n)) return fallback;
    return Math.min(max, Math.max(min, n));
}

/** 文件名安全化：保留中英文，去掉路径分隔符与非法字符。 */
export function slugify(value, fallback = 'office-doc') {
    const text = asString(value).trim()
        .replace(/[\\/:*?"<>|\u0000-\u001f]/g, '-')
        .replace(/\s+/g, '-')
        .replace(/^-+|-+$/g, '');
    return text === '' || text === '.' || text === '..' ? fallback : text.slice(0, 80);
}

/** 补上扩展名（缺省或写错时）。 */
export function ensureExtension(filePath, ext) {
    const wanted = ext.startsWith('.') ? ext : `.${ext}`;
    const current = extname(filePath).toLowerCase();
    return current === wanted.toLowerCase() ? filePath : `${filePath}${wanted}`;
}

/**
 * 规范化表格列定义。
 * 接受 `['名称','金额']` 或 `[{ title:'金额', width:16, type:'number', format:'#,##0' }]`。
 */
export function normalizeColumns(columns) {
    return asArray(columns).map((raw, index) => {
        if (typeof raw === 'string' || typeof raw === 'number') {
            return { key: `c${index}`, title: String(raw), width: 0, type: 'auto', format: '', align: '' };
        }
        const item = raw ?? {};
        const type = ['auto', 'text', 'number', 'currency', 'percent', 'date'].includes(item.type) ? item.type : 'auto';
        return {
            key: asString(item.key, `c${index}`),
            title: asString(item.title ?? item.name ?? item.label ?? item.key, `列${index + 1}`),
            width: asNumber(item.width, 0),
            type,
            format: asString(item.format, ''),
            align: asString(item.align, ''),
        };
    });
}

/** 规范化表格行：不足补空，超出截断，保证列数一致。 */
export function normalizeRows(rows, width) {
    return asArray(rows).map((row) => {
        const cells = Array.isArray(row) ? row.slice() : [row];
        while (cells.length < width) cells.push('');
        return cells.slice(0, width);
    });
}

/** 数字/日期猜测，供 Excel 与 PPT 表格自动右对齐。 */
export function classifyValue(value) {
    if (typeof value === 'number') return 'number';
    if (typeof value === 'boolean') return 'text';
    // 脚本在 vm 里构造的 Date 不满足宿主侧的 instanceof，用标签判断。
    if (Object.prototype.toString.call(value) === '[object Date]') return 'date';
    const text = asString(value).trim();
    if (text === '') return 'text';
    if (/^-?[\d,]+(\.\d+)?%$/.test(text)) return 'percent';
    if (/^-?[\d,]+(\.\d+)?$/.test(text)) return 'number';
    if (/^-?[¥$€£]\s?[\d,]+(\.\d+)?$/.test(text)) return 'currency';
    if (/^\d{4}[-/年]\d{1,2}([-/月]\d{1,2}日?)?$/.test(text)) return 'date';
    return 'text';
}

/** 把列类型 + 单元格值推进为具体类型。 */
export function cellType(columnType, value) {
    if (columnType && columnType !== 'auto') return columnType;
    return classifyValue(value);
}

/** 数字字面量：去掉千分位、货币符号、百分号。 */
export function toNumber(value) {
    const text = asString(value).trim();
    if (text === '') return Number.NaN;
    const percent = text.endsWith('%');
    const cleaned = text.replace(/[¥$€£,\s]/g, '').replace(/%$/, '');
    const n = Number.parseFloat(cleaned);
    if (!Number.isFinite(n)) return Number.NaN;
    return percent ? n / 100 : n;
}

/** 简单的递增 id 工厂。 */
export function makeCounter(prefix) {
    let n = 0;
    return () => {
        n += 1;
        return `${prefix}${n}`;
    };
}

/** 相对工作目录的展示路径（写进反馈里给模型看）。 */
export function displayPath(root, absolute) {
    const rel = relative(root, absolute);
    if (rel === '' || rel.startsWith('..') || isAbsolute(rel)) return absolute;
    return rel.split(sep).join('/');
}

/**
 * 相对路径必须落在工作目录内（`../` 逃逸当场拒绝），绝对路径按「显式选择」放行。
 *
 * 为什么需要它：插件整体允许绝对路径（文档里写着「也可以用绝对路径」），但
 * `office.archive.extract` / `office.image.fetch` / `office.preview.pdf` 的 `to`
 * 文档说的是「落到工作目录」。没有这道闸时，一个手滑的 `to: '../x'` 会把文件写到
 * 工作目录之外，而调用方以为自己只是在工作目录里起个名。
 *
 * @param {string} filePath 调用方给的 `to`
 * @param {object} env 引擎环境（要 env.root）
 * @param {string} who 报错前缀（哪个动作）
 * @returns {string} 解析后的绝对路径
 */
export function assertInsideRoot(filePath, env, who) {
    const text = String(filePath ?? '');
    if (isAbsolute(text)) return resolve(text);
    const root = resolve(env?.root ?? process.cwd());
    const absolute = resolve(root, text);
    const rel = relative(root, absolute);
    if (rel === '' || rel.startsWith('..') || isAbsolute(rel)) {
        throw new Error(`${who}：${text} 会写到工作目录之外（${absolute}）。`
            + '相对路径必须在工作目录内；确实要写到别处请给绝对路径。');
    }
    return absolute;
}

/**
 * 构造文件环境。格式模块只通过它读写，因此可以在测试里替换成内存实现。
 */
export function createEnv(options = {}) {
    const root = resolve(options.root ?? process.cwd());
    const themeResolver = options.themeResolver;
    const writes = [];
    // 读过的文件也记一份（第十九轮 P1-4）：台账要能回答「这份产物依据了什么」。
    // 只记**真的读了内容**的调用（readFile / readText）；exists / stat / list 不算依据。
    //
    // 有界：同一个文件读多次只记一条（原地 revise 会反复读同一份），最多记 64 条 ——
    // 脚本里循环读几千个文件时，env 不该跟着长成一份文件清单（台账只取前 8 条当来源）。
    const reads = [];
    const readPaths = new Set();
    const READ_TRACK_MAX = 64;
    // 覆盖前抓旧内容：编辑反馈要判断「用户在两轮之间改了什么」。
    // 只留给格式模块能抽正文的文件；同一路径只抓第一次（脚本可能连续写同一个文件）。
    const overwrites = [];
    const overwritePaths = new Set();
    const OVERWRITE_TRACK_MAX = 8;
    const OVERWRITE_BYTES_MAX = 8 * 1024 * 1024;
    // 外部来源（图片的图库页 / 许可页等）：不是本地文件，但同样是「这份产物依据了什么」。
    // 由 office.image.fetch 这类取外部素材的动作登记，office_run 把它们并进台账的 source。
    const citations = [];
    const notes = [];
    const warnings = [];
    const logs = [];

    const resolvePath = (filePath) => (isAbsolute(filePath) ? resolve(filePath) : resolve(root, filePath));

    /** 拿不到（不存在 / 没权限）时返回 undefined —— 与 `env.stat` 同口径，供下面的 sameFile 用。 */
    const statOrUndefined = (absolute) => {
        try {
            return statSync(absolute);
        } catch {
            return undefined;
        }
    };

    const noteRead = (absolute, bytes) => {
        if (readPaths.has(absolute) || reads.length >= READ_TRACK_MAX) return;
        readPaths.add(absolute);
        reads.push({ path: displayPath(root, absolute), absolute, bytes });
    };

    /** 覆盖前把旧字节留一份；读不到、太大或不是文件就跳过，不挡正常写入。 */
    const noteOverwrite = (absolute) => {
        if (options.trackOverwrites === false) return;
        if (overwritePaths.has(absolute) || overwrites.length >= OVERWRITE_TRACK_MAX) return;
        const info = statOrUndefined(absolute);
        if (info === undefined || !info.isFile() || info.size > OVERWRITE_BYTES_MAX) return;
        try {
            const bytes = readFileSync(absolute);
            overwritePaths.add(absolute);
            overwrites.push({ path: displayPath(root, absolute), absolute, bytes });
        } catch {
            // 读不到旧内容只意味着这次学不到编辑，不影响写。
        }
    };

    const env = {
        root,
        resolve: resolvePath,
        theme: themeResolver,
        // 插件配置（settings 页与组合层收敛后的那一份）。格式模块拿不到插件上下文，
        // 需要配置的地方（LaTeX 编译的引擎/超时/模板目录）从这里取；单测里可以为空。
        config: options.config !== null && typeof options.config === 'object' ? options.config : {},
        writes,
        reads,
        overwrites,
        citations,
        notes,
        warnings,
        logs,
        /**
         * 登记一条外部引用（图库页 / 许可页 / 其它网络来源）。
         * 有界：同一地址只记一次，最多 32 条 —— 批量取图时 env 不该长成一份图片清单。
         */
        cite(entry) {
            const url = typeof entry?.url === 'string' ? entry.url.trim() : '';
            if (url === '' || citations.length >= 32) return false;
            if (citations.some((item) => item.url === url)) return false;
            citations.push({
                url,
                title: typeof entry?.title === 'string' ? entry.title.slice(0, 120) : '',
                license: typeof entry?.license === 'string' ? entry.license.slice(0, 60) : '',
                kind: typeof entry?.kind === 'string' ? entry.kind.slice(0, 24) : 'source',
            });
            return true;
        },
        writeFile(filePath, data) {
            const absolute = resolvePath(filePath);
            noteOverwrite(absolute);
            mkdirSync(dirname(absolute), { recursive: true });
            const bytes = typeof data === 'string' ? Buffer.from(data, 'utf8') : Buffer.from(data);
            writeFileSync(absolute, bytes);
            const entry = { path: displayPath(root, absolute), absolute, bytes: bytes.length };
            writes.push(entry);
            return entry;
        },
        /**
         * 两个路径是不是**同一个文件**。
         *
         * 只比路径字符串会漏掉两种别名（第五十一轮独立复核打穿的一条）：硬链接与符号链接
         * 都指向同一个 inode，而 `office.files.move` 到自身的实现是「写目标 + 删源」——
         * 在别名下就是自毁。三层判据，从严到宽：
         *   1. `realpathSync` 归一（解开符号链接；任一侧不存在就跳过这层）；
         *   2. inode + 设备号相同（`ino` / `dev` 为 0 或拿不到时**不判**：Windows 的某些
         *      文件系统与网络盘不提供，误判成「同一个文件」会挡掉正常的复制）；
         *   3. 路径字符串相同（Windows 上不区分大小写）。
         */
        sameFile(left, right) {
            const a = resolvePath(left);
            const b = resolvePath(right);
            const equals = (x, y) => (process.platform === 'win32' ? x.toLowerCase() === y.toLowerCase() : x === y);
            if (equals(a, b)) return true;
            let realA;
            let realB;
            try {
                realA = realpathSync(a);
                realB = realpathSync(b);
            } catch {
                // 目标还不存在（复制到新名字）是最常见的情况：这一层跳过，交给下面两层。
                realA = undefined;
                realB = undefined;
            }
            if (realA !== undefined && realB !== undefined && equals(realA, realB)) return true;
            const infoA = statOrUndefined(a);
            const infoB = statOrUndefined(b);
            if (infoA === undefined || infoB === undefined) return false;
            if (!infoA.ino || !infoB.ino || infoA.dev !== infoB.dev) return false;
            return infoA.ino === infoB.ino;
        },
        /**
         * 整份复制一个文件（**二进制安全**：不经过 utf8，也不 JSON 化）。
         *
         * 与 `writeFile` 一样把目标记进 `writes`，所以复制出来的产物照样会被复检、
         * 进台账。源文件另记一条 `reads` —— 这一份的内容确实来自它（台账的 `source`
         * 回答的就是「这份产物依据了什么」）。
         *
         * 覆盖与否**不在这里判**：调用方（`office.files.copy` 的 overwrite 口径）先拦一道，
         * 这里只做内核动作。源文件不存在时 `statSync` 抛 ENOENT，由调用方换成可读的报错。
         */
        copyFile(fromPath, toPath) {
            const from = resolvePath(fromPath);
            const to = resolvePath(toPath);
            const info = statSync(from);
            if (!info.isFile()) throw new Error(`${displayPath(root, from)} 不是文件（目录不能整份复制）`);
            noteOverwrite(to);
            mkdirSync(dirname(to), { recursive: true });
            copyFileSync(from, to);
            noteRead(from, info.size);
            const entry = { path: displayPath(root, to), absolute: to, bytes: info.size };
            writes.push(entry);
            return entry;
        },
        /**
         * 移动 / 改名一个文件。同样是二进制安全的内核动作，目标记进 `writes`。
         *
         * 源文件**不记 `reads`**：移动之后那个路径已经不存在了，记进去会让台账的
         * `source` 指向一个查不到的文件（复制与移动在这件事上口径不同，是有意的）。
         * 跨设备时 `renameSync` 会抛 EXDEV，退回「复制 + 删源」。
         */
        moveFile(fromPath, toPath) {
            const from = resolvePath(fromPath);
            const to = resolvePath(toPath);
            const info = statSync(from);
            if (!info.isFile()) throw new Error(`${displayPath(root, from)} 不是文件（目录不能整份移动）`);
            noteOverwrite(to);
            mkdirSync(dirname(to), { recursive: true });
            try {
                renameSync(from, to);
            } catch (error) {
                if (error?.code !== 'EXDEV') throw error;
                copyFileSync(from, to);
                rmSync(from, { force: true });
            }
            const entry = { path: displayPath(root, to), absolute: to, bytes: info.size };
            writes.push(entry);
            return entry;
        },
        readFile(filePath) {
            const absolute = resolvePath(filePath);
            const data = readFileSync(absolute);
            noteRead(absolute, data.length);
            return data;
        },
        readText(filePath) {
            const absolute = resolvePath(filePath);
            const text = readFileSync(absolute, 'utf8');
            noteRead(absolute, Buffer.byteLength(text, 'utf8'));
            return text;
        },
        exists(filePath) {
            return existsSync(resolvePath(filePath));
        },
        stat(filePath) {
            try {
                return statSync(resolvePath(filePath));
            } catch {
                return undefined;
            }
        },
        list(dirPath = '.') {
            const absolute = resolvePath(dirPath);
            if (!existsSync(absolute)) return [];
            return readdirSync(absolute, { withFileTypes: true }).map((entry) => ({
                name: entry.name,
                dir: entry.isDirectory(),
                bytes: entry.isFile() ? statSync(join(absolute, entry.name)).size : 0,
            }));
        },
        remove(filePath) {
            const absolute = resolvePath(filePath);
            if (!existsSync(absolute)) return false;
            rmSync(absolute, { recursive: true, force: true });
            return true;
        },
        log(message) {
            logs.push(String(message));
        },
        warn(message) {
            warnings.push(String(message));
        },
        note(message) {
            notes.push(String(message));
        },
    };
    return env;
}

export { basename, dirname, extname, join, relative, resolve };
