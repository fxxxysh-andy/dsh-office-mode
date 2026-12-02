/**
 * 编辑反馈学习（第一百三十三轮）。
 *
 * 学的是「这个人会删什么、把什么改成什么」，不是模型权重，也不上传任何内容。
 * 所有记录都在记忆目录旁边的 .office/style 下：
 *   · profile.json      偏好统计、文档索引、最近一次 diff 摘要
 *   · baselines/<id>.txt 模型上一次写出时的正文（只在本机，用来判断用户改了什么）
 *
 * 两条入口：
 *   · learnOverwrite(path, before, after)：自动。脚本覆盖文件前抓到旧内容，
 *     若旧内容与 baseline 不同，说明用户在两轮之间改过，先学这段差异，再把
 *     baseline 更新成这次的新内容。这样不会把「模型自己重写」误当成用户偏好。
 *   · compare(path, current)：显式。当前文件与 baseline 比，差异就是用户改的。
 *
 * 隐私：不联网、不把正文写进三层记忆、baseline 限长且只留最近 40 份；
 * profile({ clear: true }) 可整目录删除。
 *
 * @module dsh-office-mode/writing-feedback
 */
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { writingSignals } from './writing.js';

const PROFILE_VERSION = 1;
const LIST_LIMIT = 20;
const DOC_LIMIT = 40;
const MAX_BASELINE_CHARS = 160000;
const MAX_BASELINE_BYTES = 512000;

const PRIVACY = '只在本机 .office/style 下保存文本片段，不上传、不写进三层记忆；profile({ clear: true }) 可清空。';

function countChars(value) {
    return Array.from(String(value ?? '').replace(/\s+/gu, '')).length;
}

function normalizeText(value) {
    return String(value ?? '').replace(/\r\n?/gu, '\n').replace(/[ \t]+/gu, ' ').trim();
}

function paragraphsOf(value) {
    return normalizeText(value)
        .split(/\n\s*\n/gu)
        .map((item) => item.trim())
        .filter((item) => item !== '');
}

function cleanLine(value) {
    return String(value ?? '').replace(/^[-*+>#\s]+/u, '').replace(/^\d+[.)、]\s*/u, '').trim();
}

function firstSentence(value, limit = 60) {
    const clean = cleanLine(value);
    const sentence = clean.split(/(?<=[。！？!?…])/u)[0] ?? clean;
    return Array.from(sentence).slice(0, limit).join('');
}

function classifyDeletion(value) {
    const clean = cleanLine(value);
    if (/^(?:首先|其次|再次|最后|再者|此外|同时|因此|所以|总之|综上|综上所述|总而言之|总的来说|由此可见|值得注意的是|不难发现|众所周知)[，,：:；;]?$/u.test(clean)) return 'filler';
    if (/^(?:本文将|本节|下面|接下来|我们来看|先说|简单说|需要指出|值得一提的是|先给结论|先说结论)/u.test(clean)) return 'meta';
    if (/(?:可能|或许|也许|大概|似乎|一定程度上|在某种意义上)/u.test(clean) && countChars(clean) <= 40) return 'hedge';
    if (countChars(clean) < 8 && !/\d|[A-Za-z]/u.test(clean)) return 'empty';
    return 'other';
}

function detailAddition(value) {
    return /\d|例如|比如|举个例子|具体|根据|数据|报告|%|第[一二三四五六七八九十]/u.test(value);
}

/** 段落级 LCS；超过 500×500 时退化为「公共前后缀 + 中段按序配对」，避免长文卡住。 */
function pairedOps(left, right) {
    const ops = [];
    let prefix = 0;
    while (prefix < left.length && prefix < right.length && left[prefix] === right[prefix]) prefix += 1;
    let suffix = 0;
    while (suffix < left.length - prefix && suffix < right.length - prefix
        && left[left.length - 1 - suffix] === right[right.length - 1 - suffix]) suffix += 1;
    for (let i = 0; i < prefix; i += 1) ops.push({ kind: 'same', text: left[i] });
    const midLeft = left.slice(prefix, left.length - suffix);
    const midRight = right.slice(prefix, right.length - suffix);
    const shared = Math.min(midLeft.length, midRight.length);
    for (let i = 0; i < shared; i += 1) {
        ops.push({ kind: 'del', text: midLeft[i] });
        ops.push({ kind: 'add', text: midRight[i] });
    }
    for (let i = shared; i < midLeft.length; i += 1) ops.push({ kind: 'del', text: midLeft[i] });
    for (let i = shared; i < midRight.length; i += 1) ops.push({ kind: 'add', text: midRight[i] });
    for (let i = suffix; i > 0; i -= 1) ops.push({ kind: 'same', text: left[left.length - i] });
    return ops;
}

function lcsOps(left, right) {
    const n = left.length;
    const m = right.length;
    if (n === 0) return right.map((text) => ({ kind: 'add', text }));
    if (m === 0) return left.map((text) => ({ kind: 'del', text }));
    if (n * m > 250000) return pairedOps(left, right);
    const dp = Array.from({ length: n + 1 }, () => new Int32Array(m + 1));
    for (let i = n - 1; i >= 0; i -= 1) {
        for (let j = m - 1; j >= 0; j -= 1) {
            dp[i][j] = left[i] === right[j]
                ? dp[i + 1][j + 1] + 1
                : Math.max(dp[i + 1][j], dp[i][j + 1]);
        }
    }
    const ops = [];
    let i = 0;
    let j = 0;
    while (i < n && j < m) {
        if (left[i] === right[j]) {
            ops.push({ kind: 'same', text: left[i] });
            i += 1;
            j += 1;
        } else if (dp[i + 1][j] >= dp[i][j + 1]) {
            ops.push({ kind: 'del', text: left[i] });
            i += 1;
        } else {
            ops.push({ kind: 'add', text: right[j] });
            j += 1;
        }
    }
    while (i < n) { ops.push({ kind: 'del', text: left[i] }); i += 1; }
    while (j < m) { ops.push({ kind: 'add', text: right[j] }); j += 1; }
    return ops;
}

function splitPair(from, to) {
    const a = Array.from(from);
    const b = Array.from(to);
    let prefix = 0;
    while (prefix < a.length && prefix < b.length && a[prefix] === b[prefix]) prefix += 1;
    let suffix = 0;
    while (suffix < a.length - prefix && suffix < b.length - prefix
        && a[a.length - 1 - suffix] === b[b.length - 1 - suffix]) suffix += 1;
    return {
        from: a.slice(prefix, a.length - suffix).join('').trim(),
        to: b.slice(prefix, b.length - suffix).join('').trim(),
    };
}

/**
 * 纯 diff：把两段正文按段落比较，返回删除 / 新增 / 替换。
 * 不读写磁盘；同段落只改空白或标点会被忽略。
 */
export function diffWriting(before, after) {
    const left = paragraphsOf(before);
    const right = paragraphsOf(after);
    const ops = lcsOps(left, right);
    const deletions = [];
    const additions = [];
    const replacements = [];
    let deletedChars = 0;
    let addedChars = 0;
    let pendingDel = [];
    let pendingAdd = [];

    const flush = () => {
        const shared = Math.min(pendingDel.length, pendingAdd.length);
        for (let i = 0; i < shared; i += 1) {
            const fromText = pendingDel[i];
            const toText = pendingAdd[i];
            if (normalizeText(fromText) === normalizeText(toText)) continue;
            deletedChars += countChars(fromText);
            addedChars += countChars(toText);
            const middle = splitPair(fromText, toText);
            if (middle.from === '' && middle.to === '') continue;
            if (middle.from === '') {
                const text = firstSentence(middle.to);
                if (text !== '') additions.push({ text, detail: detailAddition(text) });
                continue;
            }
            if (middle.to === '') {
                deletions.push({ text: cleanLine(middle.from), kind: classifyDeletion(middle.from) });
                continue;
            }
            replacements.push({
                from: firstSentence(middle.from, 80),
                to: firstSentence(middle.to, 80),
            });
        }
        for (let i = shared; i < pendingDel.length; i += 1) {
            const text = cleanLine(pendingDel[i]);
            if (text === '') continue;
            deletedChars += countChars(text);
            deletions.push({ text, kind: classifyDeletion(text) });
        }
        for (let i = shared; i < pendingAdd.length; i += 1) {
            const text = firstSentence(pendingAdd[i]);
            if (text === '') continue;
            addedChars += countChars(text);
            additions.push({ text, detail: detailAddition(text) });
        }
        pendingDel = [];
        pendingAdd = [];
    };

    for (const op of ops) {
        if (op.kind === 'same') flush();
        else if (op.kind === 'del') pendingDel.push(op.text);
        else pendingAdd.push(op.text);
    }
    flush();
    return {
        changes: deletions.length + additions.length + replacements.length,
        deletions: deletions.slice(0, 40),
        additions: additions.slice(0, 40),
        replacements: replacements.slice(0, 40),
        stats: {
            beforeChars: countChars(before),
            afterChars: countChars(after),
            deletedChars,
            addedChars,
            paragraphsBefore: left.length,
            paragraphsAfter: right.length,
        },
    };
}

function keyOf(path) {
    return createHash('sha1').update(String(path)).digest('hex').slice(0, 16);
}

function emptyProfile() {
    return {
        version: PROFILE_VERSION,
        updatedAt: null,
        docs: {},
        avoidPhrases: [],
        rewrites: [],
        addPatterns: [],
        metrics: {
            learnedDocs: 0,
            learnedEdits: 0,
            deletedChars: 0,
            addedChars: 0,
            replacements: 0,
            additions: 0,
        },
    };
}

function bump(list, value, extra = {}) {
    if (typeof value !== 'string' || value.trim() === '') return;
    const clean = value.trim();
    const found = list.find((item) => item.text === clean && (extra.kind === undefined || item.kind === extra.kind));
    if (found !== undefined) {
        found.count += 1;
        found.lastAt = new Date().toISOString();
        return;
    }
    list.push({ text: clean, count: 1, lastAt: new Date().toISOString(), ...extra });
    list.sort((left, right) => right.count - left.count);
    if (list.length > LIST_LIMIT) list.length = LIST_LIMIT;
}

/**
 * 编辑反馈的存储路径：默认在记忆目录旁边的 .office/style。
 * memory.dir 自定义时取它的兄弟目录 style，不把文风档案混进三层记忆。
 */
export function feedbackPaths(root, memoryConfig = {}) {
    const base = resolve(root ?? process.cwd());
    const configured = typeof memoryConfig?.styleDir === 'string' && memoryConfig.styleDir.trim() !== ''
        ? memoryConfig.styleDir
        : undefined;
    const memoryDir = typeof memoryConfig?.dir === 'string' && memoryConfig.dir.trim() !== ''
        ? resolve(base, memoryConfig.dir)
        : join(base, '.office', 'memory');
    const dir = configured === undefined ? join(dirname(memoryDir), 'style') : resolve(base, configured);
    return { dir, profile: join(dir, 'profile.json'), baselines: join(dir, 'baselines') };
}

function displayPathLike(root, value) {
    const absolute = resolve(root, String(value));
    const rel = relative(root, absolute);
    return rel === '' || rel.startsWith('..') ? absolute : rel;
}

/**
 * 创建编辑反馈存储。root 是工作目录，memory 是插件配置里的记忆配置。
 */
export function createWritingFeedback(options = {}) {
    const root = resolve(options.root ?? process.cwd());
    const paths = feedbackPaths(root, options.memory ?? {});
    const memoryConfig = options.memory ?? {};

    const load = () => {
        try {
            if (!existsSync(paths.profile)) return emptyProfile();
            const parsed = JSON.parse(readFileSync(paths.profile, 'utf8'));
            return parsed !== null && typeof parsed === 'object' ? { ...emptyProfile(), ...parsed } : emptyProfile();
        } catch {
            return emptyProfile();
        }
    };

    const save = (profile) => {
        mkdirSync(paths.dir, { recursive: true });
        const temp = paths.profile + '.tmp';
        writeFileSync(temp, JSON.stringify(profile, null, 2) + '\n', 'utf8');
        renameSync(temp, paths.profile);
    };

    const baselinePath = (path) => join(paths.baselines, keyOf(displayPathLike(root, path)) + '.txt');

    const readBaseline = (path) => {
        const file = baselinePath(path);
        try {
            return existsSync(file) ? readFileSync(file, 'utf8') : undefined;
        } catch {
            return undefined;
        }
    };

    const remember = (path, text, options2 = {}) => {
        const value = String(text ?? '');
        if (value.trim() === '') return { ok: false, code: 'empty-text' };
        mkdirSync(paths.baselines, { recursive: true });
        const clipped = Array.from(value).slice(0, MAX_BASELINE_CHARS).join('');
        const bytes = Buffer.byteLength(clipped, 'utf8');
        const stored = bytes > MAX_BASELINE_BYTES ? Buffer.from(clipped, 'utf8').subarray(0, MAX_BASELINE_BYTES).toString('utf8') : clipped;
        writeFileSync(baselinePath(path), stored, 'utf8');
        const profile = load();
        const key = keyOf(displayPathLike(root, path));
        const previous = profile.docs[key] ?? {};
        profile.docs[key] = {
            ...previous,
            path: displayPathLike(root, path),
            format: options2.format ?? previous.format ?? null,
            chars: countChars(value),
            updatedAt: new Date().toISOString(),
        };
        const keys = Object.keys(profile.docs);
        if (keys.length > DOC_LIMIT) {
            const drop = keys
                .map((item) => ({ key: item, at: profile.docs[item].updatedAt ?? '' }))
                .sort((left, right) => left.at.localeCompare(right.at))
                .slice(0, keys.length - DOC_LIMIT);
            for (const item of drop) {
                try {
                    rmSync(baselinePath(profile.docs[item.key].path), { force: true });
                } catch {
                    // 删不掉旧 baseline 不影响偏好统计；下次还会再尝试。
                }
                delete profile.docs[item.key];
            }
        }
        save(profile);
        return { ok: true, code: 'baseline-created', path: displayPathLike(root, path) };
    };

    const applyDiff = (profile, diff) => {
        const now = new Date().toISOString();
        for (const item of diff.deletions) {
            if (item.kind === 'other' && countChars(item.text) > 40) continue;
            bump(profile.avoidPhrases, item.text, { kind: item.kind });
        }
        for (const item of diff.replacements) {
            if (countChars(item.from) > 80 || countChars(item.to) > 80) continue;
            bump(profile.rewrites, item.to, { from: item.from });
        }
        for (const item of diff.additions) {
            if (countChars(item.text) > 80) continue;
            bump(profile.addPatterns, item.text, { detail: item.detail });
        }
        profile.metrics.learnedEdits += diff.changes;
        profile.metrics.deletedChars += diff.stats.deletedChars;
        profile.metrics.addedChars += diff.stats.addedChars;
        profile.metrics.replacements += diff.replacements.length;
        profile.metrics.additions += diff.additions.length;
        profile.updatedAt = now;
    };

    const lessonsOf = (diff, profile) => {
        const lessons = [];
        const avoid = profile.avoidPhrases.filter((item) => item.count > 0).slice(0, 3);
        for (const item of avoid) {
            const kindLabel = item.kind === 'filler' ? '连接词骨架' : item.kind === 'meta' ? '写作提示语' : item.kind === 'hedge' ? '模糊限定' : '空泛句';
            lessons.push('你删掉了「' + item.text + '」' + item.count + ' 次：这类' + kindLabel + '可以直接省。');
        }
        const rewrites = profile.rewrites.slice(0, 2);
        for (const item of rewrites) {
            lessons.push('你把「' + item.from + '」改成「' + item.text + '」' + item.count + ' 次：保留这种具体化。');
        }
        const details = profile.addPatterns.filter((item) => item.detail === true).length;
        if (details > 0) lessons.push('你在 ' + details + ' 处补了数字 / 例子 / 具体来源：保留这个习惯。');
        if (lessons.length === 0) lessons.push('这次没有可归纳的删改偏好；继续记录，样本多了再回看。');
        return lessons;
    };

    const learnDiff = (profile, path, before, after, format) => {
        const diff = diffWriting(before, after);
        if (diff.changes === 0) return { ok: true, learned: false, code: 'no-change', diff, lessons: ['只检测到空白或标点变化，不计入偏好。'] };
        applyDiff(profile, diff);
        const key = keyOf(displayPathLike(root, path));
        const previous = profile.docs[key] ?? {};
        profile.docs[key] = {
            ...previous,
            path: displayPathLike(root, path),
            format: format ?? previous.format ?? null,
            chars: diff.stats.afterChars,
            learnedAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
            edits: (previous.edits ?? 0) + diff.changes,
            lastDiff: { changes: diff.changes, deletions: diff.deletions.length, additions: diff.additions.length, replacements: diff.replacements.length },
        };
        profile.metrics.learnedDocs += previous.learnedAt === undefined ? 1 : 0;
        save(profile);
        return {
            ok: true,
            learned: true,
            code: 'learned',
            path: displayPathLike(root, path),
            changes: diff.changes,
            counts: { deletions: diff.deletions.length, additions: diff.additions.length, replacements: diff.replacements.length },
            lessons: lessonsOf(diff, profile),
            diff: { ...diff, deletions: diff.deletions.slice(0, 6), additions: diff.additions.slice(0, 6), replacements: diff.replacements.slice(0, 6) },
            privacy: PRIVACY,
        };
    };

    const api = {
        paths,
        readBaseline,

        /** 只记 baseline，不学习；用于第一次生成后的初始化。 */
        remember(path, text, options2 = {}) {
            return remember(path, text, options2);
        },

        /** 显式学习：当前文件与 baseline 的差异就是用户改的。 */
        compare(path, currentText, options2 = {}) {
            const baseline = readBaseline(path);
            if (baseline === undefined) {
                remember(path, currentText, options2);
                return {
                    ok: true,
                    learned: false,
                    code: 'baseline-created',
                    path: displayPathLike(root, path),
                    lessons: ['这是第一次记录这份文档的 baseline；下一次再对比，才能学到你改了什么。'],
                    privacy: PRIVACY,
                };
            }
            if (normalizeText(baseline) === normalizeText(currentText)) {
                return { ok: true, learned: false, code: 'no-change', path: displayPathLike(root, path), lessons: ['当前文件与 baseline 一致，没有可学的编辑。'], privacy: PRIVACY };
            }
            const profile = load();
            const result = learnDiff(profile, path, baseline, currentText, options2.format);
            remember(path, currentText, options2);
            return result;
        },

        /**
         * 自动学习：before 是脚本覆盖前的旧文件内容。
         * 只有「旧内容 ≠ baseline」才说明用户改过；否则只是模型自己重写，不学。
         */
        learnOverwrite(path, beforeText, afterText, options2 = {}) {
            const baseline = readBaseline(path);
            if (baseline === undefined) {
                remember(path, afterText, options2);
                return { ok: true, learned: false, code: 'baseline-created', path: displayPathLike(root, path) };
            }
            let result = { ok: true, learned: false, code: 'no-change' };
            if (normalizeText(beforeText) !== normalizeText(baseline)) {
                const profile = load();
                result = learnDiff(profile, path, baseline, beforeText, options2.format);
            }
            remember(path, afterText, options2);
            return result;
        },

        /** 汇总当前偏好；clear:true 时先整目录删除。 */
        profile(options2 = {}) {
            if (options2.clear === true) {
                rmSync(paths.dir, { recursive: true, force: true });
                return { ok: true, cleared: true, dir: paths.dir, privacy: PRIVACY };
            }
            const profile = load();
            const docs = Object.values(profile.docs).sort((left, right) => String(right.updatedAt ?? '').localeCompare(String(left.updatedAt ?? '')));
            return {
                ok: true,
                dir: displayPathLike(root, paths.dir),
                version: profile.version,
                updatedAt: profile.updatedAt,
                docs: docs.length,
                learnedDocs: profile.metrics.learnedDocs,
                metrics: profile.metrics,
                avoidPhrases: profile.avoidPhrases.slice(0, 8),
                rewrites: profile.rewrites.slice(0, 8),
                addPatterns: profile.addPatterns.slice(0, 5),
                recentDocs: docs.slice(0, 5).map((doc) => ({ path: doc.path, format: doc.format, edits: doc.edits ?? 0, updatedAt: doc.updatedAt })),
                privacy: PRIVACY,
            };
        },
    };
    return api;
}
