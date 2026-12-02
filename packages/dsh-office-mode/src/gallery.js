/**
 * 审美参考图库（不是 OCR）：原图保存、缩略图、审美描述与标签、手工整理、可解释检索。
 *
 * ## 这一层负责什么
 *
 *   originals/<sha256>.<ext>   原图，按内容哈希寻址；同内容天然去重（ext 由魔数定：png/jpeg/gif/webp/avif）
 *   thumbs/<sha256>.jpg        缩略图（Pillow 优先、ffmpeg 兜底；两者都不可用时明确回执，
 *                              不假装有。AVIF 默认走 ffmpeg 解首帧；都没有时只存原图、thumb 记 null）
 *   manifest.json              真源：事实、审美描述、手工标签/分类/收藏分开存
 *   vectors/text/<key>/<id>.json   文本空间向量（描述 + 标签），key 含模型 + 维度 + 版本
 *   vectors/image/<key>/<id>.json  图文对齐空间向量，key 含通道 + 端点 + 模型 + 维度 + 版本
 *
 * ## 三条不可妥协的纪律
 *
 * 1. **事实与审美分开**：facts 只放哈希、字节、宽高、MIME 与调用方给的来源；
 *    审美描述单独放 aesthetic；用户手工标签/分类/收藏放 manual。不推断作者/版权。
 * 2. **两个向量空间绝不混比**：文本向量与图片向量分目录、分 key、分读取路径；
 *    没有配置多模态 embedding、或探针（文本与图片同维）没过时，图文信号明确跳过，
 *    绝不拿文本向量去比图片向量，也不写占位向量。
 * 3. **默认不联网**：描述图片、探针、图片向量化都要显式 allowUpload:true；
 *    文本向量化只上传描述/标签文本（走已有的 embedding 配置），同样在回执里说明。
 *
 * 检索是可解释的融合：词法、标签精确匹配、文本向量、图文对齐向量四路，
 * 每路单独给分，并报告哪一路被用了/被跳过及原因。没有语义能力时就说没有，
 * 不把本地哈希向量包装成「语义召回」。
 *
 * @module dsh-office-mode/gallery
 */
import { createHash, randomUUID } from 'node:crypto';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { realpathSync } from 'node:fs';
import { mkdir, open, readFile, readdir, realpath, rename, stat, unlink, writeFile } from 'node:fs/promises';
import { homedir, hostname } from 'node:os';
import { basename, dirname, isAbsolute, join, relative, resolve } from 'node:path';
import { sniffImageBytes, sniffUnsupportedImage } from './image-bytes.js';
import {
    LOCAL_EMBEDDING_MODEL,
    asVector,
    canUseRemoteEmbedding,
    cosineSimilarity,
    embedTexts,
} from './kb-embed.js';
import { kbTokens } from './kb.js';
import {
    GALLERY_PROMPT_VERSION,
    IMAGE_EMBED_VERSION,
    createImageEmbedder,
    describeImage,
    imageEmbeddingReady,
    normalizeGalleryConfig,
    parseAestheticJson,
    probeImageEmbedding,
    visionReady,
} from './gallery-model.js';

/** 图库数据版本：结构变了就升它（manifest 里的 version）。 */
export const GALLERY_VERSION = 2;
export const GALLERY_DIRNAME = 'gallery';
/** 单张图上限：原图保存、缩略图、向量化共用这一条。 */
export const MAX_IMAGE_BYTES = 20 * 1024 * 1024;
/** 解码前的像素上限：挡「小文件大画布」的解压炸弹。 */
export const MAX_PIXELS = 60 * 1000 * 1000;

/** 多模态端点自己的单图/单请求上限（官方文档口径，按十进制 MB）。 */
const IMAGE_EMBED_LIMITS = Object.freeze({
    voyage: { bytes: 20_000_000, pixels: 16_000_000 },
    cohere: { bytes: 5_000_000, requestBytes: 20_000_000 },
});
export const MAX_TAGS = 40;
export const MAX_TAG_CHARS = 48;
export const MAX_NOTE_CHARS = 2000;
export const MAX_NAME_CHARS = 120;
export const MAX_DESCRIPTION_CHARS = 600;
export const MAX_CATEGORY_CHARS = 40;
export const MAX_FOLDER_CHARS = 200;
export const MAX_FOLDER_NAME_CHARS = 40;
export const MAX_FOLDER_DEPTH = 8;
export const AESTHETIC_FACETS = ['subject', 'composition', 'light', 'material', 'mood'];
export const SUMMARY_MAX = 600;
export const PALETTE_MAX = 8;
export const TEXT_VECTOR_VERSION = 'text-v1';
export const DEFAULT_WEIGHTS = { lexical: 0.34, tag: 0.1, textVector: 0.3, imageText: 0.26, imageImage: 0.26 };

/** 向量读盘缓存（进程内 LRU）：检索按候选逐张读 vectors/*.json，不缓存时每次都要读上千个小文件。 */
const VECTOR_CACHE = new Map();
const VECTOR_CACHE_MAX = 4096;

/** 视觉/多模态端点普遍只收这几种位图；AVIF/BMP/ICO 这些要先换成 JPEG 再发。 */
const MODEL_IMAGE_MEDIA = new Set(['image/png', 'image/jpeg', 'image/webp']);

function modelImageMediaSafe(mediaType) {
    return MODEL_IMAGE_MEDIA.has(String(mediaType || '').toLowerCase());
}

/** 跨进程 manifest 锁：锁只罩住本地读改写，不跨云端请求。 */
const MANIFEST_LOCK_FILE = 'manifest.lock';
const MANIFEST_LOCK_TIMEOUT_MS = 15000;
const MANIFEST_LOCK_STALE_MS = 120000;

const execFileAsync = promisify(execFile);

/** 图库在磁盘上的固定布局。 */
export function galleryPaths(root) {
    const base = resolve(root);
    return {
        root: base,
        manifest: join(base, 'manifest.json'),
        originals: join(base, 'originals'),
        thumbs: join(base, 'thumbs'),
        vectors: join(base, 'vectors'),
    };
}

function asText(value) {
    if (typeof value === 'string') return value;
    if (value === null || value === undefined) return '';
    return String(value);
}

function sha256Hex(value) {
    return createHash('sha256').update(value).digest('hex');
}

export function hashBytes(bytes) {
    return sha256Hex(bytes);
}

/** 去掉控制字符、折叠空白、限长；审美描述与标签都走这里，避免把不可信文本原样塞进 UI。 */
export function cleanText(value, max = 200) {
    const text = asText(value)
        .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
    return text.length > max ? text.slice(0, max) : text;
}

/**
 * 文件夹路径规范化：只做逻辑分层，不落成真实目录。
 * 接受 / 或 \\\\ 分隔、首尾斜杠与多余空格；拒绝 . / ..（避免把 UI 路径变成
 * 越界语义）、超过 8 层或单段超过 40 字。空串表示「根目录 / 未归类」。
 */
function folderPathOf(raw) {
    const text = asText(raw).trim();
    if (text === '') return { ok: true, path: '' };
    const out = [];
    for (const part of text.replace(/\\/g, '/').split('/')) {
        const name = part
            .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
        if (name === '') continue;
        if (name === '.' || name === '..') {
            return { ok: false, error: '文件夹路径不能包含 . 或 ..：' + text };
        }
        if (/^\.+$/.test(name)) {
            return { ok: false, error: '文件夹名不能只有点：' + name };
        }
        if (name.length > MAX_FOLDER_NAME_CHARS) {
            return { ok: false, error: '文件夹名太长（最多 ' + MAX_FOLDER_NAME_CHARS + ' 字）：' + name };
        }
        out.push(name);
    }
    if (out.length > MAX_FOLDER_DEPTH) {
        return { ok: false, error: '文件夹层级太深（最多 ' + MAX_FOLDER_DEPTH + ' 层）：' + text };
    }
    const path = out.join('/');
    if (path.length > MAX_FOLDER_CHARS) {
        return { ok: false, error: '文件夹路径太长（最多 ' + MAX_FOLDER_CHARS + ' 字）：' + path };
    }
    return { ok: true, path };
}

/** 规范化文件夹路径；非法路径抛错，调用方要转成明确的 bad-folder 回执。 */
export function normalizeFolderPath(raw) {
    const result = folderPathOf(raw);
    if (!result.ok) throw new Error(result.error);
    return result.path;
}

/** 路径的祖先链（含自身）：A/B/C → A、A/B、A/B/C。 */
function folderChain(path) {
    const out = [];
    if (path === '') return out;
    const parts = path.split('/');
    for (let index = 1; index <= parts.length; index += 1) out.push(parts.slice(0, index).join('/'));
    return out;
}

function folderOf(item) {
    return asText(item?.manual?.folder);
}

function folderFilterOf(filter) {
    const parsed = folderPathOf(filter?.folder);
    if (!parsed.ok) return null;
    return parsed.path;
}

/** 标签规范化：支持数组或逗号串；去空白、去重（不分大小写）、限长限量。 */
export function normalizeTags(raw) {
    const list = Array.isArray(raw)
        ? raw
        : (typeof raw === 'string' && raw.trim() !== '' ? raw.split(/[,，、;；\n]+/) : []);
    const seen = new Set();
    const tags = [];
    for (const item of list) {
        const tag = cleanText(item, MAX_TAG_CHARS);
        if (tag === '') continue;
        const key = tag.toLowerCase();
        if (seen.has(key)) continue;
        seen.add(key);
        tags.push(tag);
        if (tags.length >= MAX_TAGS) break;
    }
    return tags;
}

/** 审美描述规范化：只保留六个画面维度 + palette + summary + tags；作者/版权类字段直接丢弃。 */
const DROPPED_AESTHETIC_FIELDS = ['author', 'artist', 'copyright', 'credit', 'license', 'owner', 'source'];

export function normalizeAesthetic(raw, meta = {}) {
    const source = raw !== null && typeof raw === 'object' && !Array.isArray(raw) ? raw : {};
    const out = {};
    for (const facet of AESTHETIC_FACETS) {
        out[facet] = cleanText(source[facet], facet === 'subject' || facet === 'composition' ? 200 : 140);
    }
    out.palette = normalizeTags(source.palette).slice(0, PALETTE_MAX).map((color) => cleanText(color, 40));
    out.summary = cleanText(source.summary, SUMMARY_MAX);
    out.tags = normalizeTags(source.tags).slice(0, 24);
    out.source = 'model';
    out.channel = cleanText(meta.channel, 20);
    out.provider = cleanText(meta.provider, 80);
    out.model = cleanText(meta.model, 120);
    out.promptVersion = cleanText(meta.promptVersion ?? '', 40);
    out.generatedAt = cleanText(meta.generatedAt ?? new Date().toISOString(), 40);
    const dropped = Object.keys(source).filter((key) => DROPPED_AESTHETIC_FIELDS.includes(key.toLowerCase()));
    if (dropped.length > 0) out.droppedFields = dropped;
    return out;
}

/**
 * 参与检索的文本：只拼名称、审美描述、用户改写的描述、标签、分类与细节；
 * **不拼来源路径/哈希/尺寸**这些事实字段（否则「搜 1920」会把所有大图都召回，
 * 语义也全被污染）。改写描述存在时不再重复模型总结，避免两段近义文本互相稀释。
 */
export function documentTextOf(item) {
    const aesthetic = item?.aesthetic ?? {};
    const manual = item?.manual ?? {};
    const parts = [];
    if (cleanText(manual.name, MAX_NAME_CHARS) !== '') parts.push(cleanText(manual.name, MAX_NAME_CHARS));
    for (const facet of AESTHETIC_FACETS) {
        if (cleanText(aesthetic[facet], 400) !== '') parts.push(cleanText(aesthetic[facet], 400));
    }
    for (const color of aesthetic.palette ?? []) {
        const text = cleanText(color, 64);
        if (text !== '') parts.push(text);
    }
    const description = cleanText(manual.description, MAX_DESCRIPTION_CHARS) || cleanText(aesthetic.summary, SUMMARY_MAX);
    if (description !== '') parts.push(description);
    for (const tag of aesthetic.tags ?? []) {
        const text = cleanText(tag, MAX_TAG_CHARS);
        if (text !== '') parts.push(text);
    }
    for (const tag of manual.tags ?? []) {
        const text = cleanText(tag, MAX_TAG_CHARS);
        if (text !== '') parts.push(text);
    }
    if (cleanText(manual.category, MAX_CATEGORY_CHARS) !== '') parts.push(cleanText(manual.category, MAX_CATEGORY_CHARS));
    if (cleanText(manual.note, MAX_NOTE_CHARS) !== '') parts.push(cleanText(manual.note, MAX_NOTE_CHARS));
    return parts.join(' ').trim();
}

export function documentHashOf(item) {
    return sha256Hex(documentTextOf(item));
}

function digest12(text) {
    return sha256Hex(text).slice(0, 12);
}

/** 文本向量目录名：模型 + 维度 + 版本都进 key，换模型不会读到旧空间。 */
export function textVectorKey(model, dim) {
    return 'txt_' + digest12(asText(model) + '|' + dim + '|' + TEXT_VECTOR_VERSION) + '__' + dim;
}

/** 图文对齐空间的稳定标识：通道 + 端点 + 模型 + 版本（不含维度，维度在目录名里）。 */
export function imageSpaceKey(imageConfig) {
    const cfg = imageConfig ?? {};
    return digest12([cfg.provider, cfg.baseURL, cfg.model, IMAGE_EMBED_VERSION].join('|'));
}

export function imageVectorKey(imageConfig, dim) {
    return 'img_' + imageSpaceKey(imageConfig) + '__' + dim;
}

function isInside(parent, target) {
    const rel = relative(parent, target);
    return rel === '' || (!rel.startsWith('..') && !isAbsolute(rel));
}

function sleep(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Windows 上 rename 可能被杀毒 / 索引器 / 仍开着的句柄瞬时挡住（EPERM/EBUSY）。
 * 只重试这几类瞬时错误，重试耗尽就把原始错误抛出去，不吞掉。
 */
async function renameWithRetry(from, to, attempts = 8) {
    let last;
    for (let index = 0; index < attempts; index += 1) {
        try {
            await rename(from, to);
            return;
        } catch (error) {
            last = error;
            const transient = error?.code === 'EPERM' || error?.code === 'EACCES' || error?.code === 'EBUSY';
            if (!transient || index === attempts - 1) throw error;
            await sleep(10 + index * 15);
        }
    }
    throw last;
}

async function writeAtomic(target, data) {
    await mkdir(dirname(target), { recursive: true });
    const tmp = target + '.tmp-' + process.pid + '-' + Math.random().toString(16).slice(2);
    await writeFile(tmp, data);
    try {
        await renameWithRetry(tmp, target);
    } catch (error) {
        try { await unlink(tmp); } catch { /* 临时文件可能已经被 rename 或不在 */ }
        throw new Error('原子写 ' + target + ' 失败（' + (error?.code ?? 'unknown') + '）：' + (error?.message ?? String(error)));
    }
}

/**
 * Pillow 缩略图生成器（可选依赖）。Pillow 不在时返回 ok:false 与原因，
 * 图库照常保存原图，只是没有缩略图 —— 不拿原图冒充缩略图。
 */
export function createPillowThumbnailer({ python = 'python', timeoutMs = 30000 } = {}) {
    const script = [
        'import sys',
        'from PIL import Image',
        'src, dst, side = sys.argv[1], sys.argv[2], int(sys.argv[3])',
        'im = Image.open(src)',
        'im.draft("RGB", (side, side))',
        'im.thumbnail((side, side))',
        'if im.mode in ("RGBA", "LA", "P"):',
        '    im = im.convert("RGBA")',
        '    bg = Image.new("RGB", im.size, (255, 255, 255))',
        '    bg.paste(im, mask=im.split()[-1])',
        '    im = bg',
        'elif im.mode != "RGB":',
        '    im = im.convert("RGB")',
        'im.save(dst, "JPEG", quality=82, optimize=True)',
    ].join('\n');
    return async function pillowThumbnail({ sourcePath, targetPath, maxSide = 480 }) {
        try {
            await execFileAsync(python, ['-c', script, sourcePath, targetPath, String(maxSide)], {
                timeout: timeoutMs,
                windowsHide: true,
                maxBuffer: 1024 * 1024,
                // Windows 上 Python 往管道写 traceback 时若按 ANSI 代码页编码，中文路径
                // 在 Node 侧会变成乱码（能力面板里的「路径错误」就是它）。强制 UTF-8。
                env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1' },
            });
        } catch (error) {
            const stderr = typeof error?.stderr === 'string' ? error.stderr.trim() : '';
            return { ok: false, reason: 'Pillow 缩略图失败：' + (stderr || error?.message || String(error)) };
        }
        try {
            const info = await stat(targetPath);
            if (info.size === 0) return { ok: false, reason: 'Pillow 生成的缩略图是空文件。' };
            return { ok: true, mediaType: 'image/jpeg' };
        } catch {
            return { ok: false, reason: 'Pillow 没有写出缩略图文件。' };
        }
    };
}

/**
 * ffmpeg 缩略图生成器（可选依赖）：Pillow 读不了的 AVIF / HEIC 等交给 ffmpeg 解首帧。
 *
 * 不依赖 Pillow 的 AVIF 插件；ffmpeg 不在时返回 ok:false 与原因，原图照样保存。
 * 输出统一是 JPEG（浏览器与视觉端点都收），长边限制由 scale 表达式完成。
 */
/**
 * ffmpeg 全尺寸转 JPEG：AVIF / HEIC 入库时直接转成 JPEG，后续缩略图、视觉描述、
 * 浏览器预览都只面对一种格式。只限制极端大的长边（默认 8192），不做 480 缩略。
 *
 * 输出文件常常没有 .jpg 扩展名（临时名），所以必须显式 -f image2；否则 ffmpeg
 * 会拒绝猜容器（实测「Unable to choose an output format」）。
 */
export function createFfmpegJpegConverter({ ffmpeg = process.env.FFMPEG_PATH || 'ffmpeg', timeoutMs = 60000, maxSide = 8192, quality = 2 } = {}) {
    return async function ffmpegJpeg({ sourcePath, targetPath }) {
        const side = Number.isFinite(Number(maxSide)) ? Math.max(16, Math.trunc(Number(maxSide))) : 8192;
        const args = ['-hide_banner', '-v', 'error', '-y', '-i', sourcePath, '-frames:v', '1'];
        // 只在长边超过上限时缩放；常规图片保持原尺寸，避免「转格式」变成「降清晰度」。
        args.push('-vf', `scale=w='min(${side},iw)':h=-2`);
        args.push('-c:v', 'mjpeg', '-q:v', String(Math.min(31, Math.max(2, Math.trunc(Number(quality) || 2)))));
        args.push('-f', 'image2', targetPath);
        try {
            await execFileAsync(ffmpeg, args, {
                timeout: timeoutMs,
                windowsHide: true,
                maxBuffer: 4 * 1024 * 1024,
            });
        } catch (error) {
            const stderr = typeof error?.stderr === 'string' ? error.stderr.trim() : '';
            return { ok: false, reason: 'ffmpeg 转 JPEG 失败：' + (stderr || error?.message || String(error)) };
        }
        try {
            const info = await stat(targetPath);
            if (info.size === 0) return { ok: false, reason: 'ffmpeg 转出来的 JPEG 是空文件。' };
            return { ok: true, mediaType: 'image/jpeg' };
        } catch {
            return { ok: false, reason: 'ffmpeg 没有写出 JPEG 文件。' };
        }
    };
}

export function createFfmpegThumbnailer({ ffmpeg = process.env.FFMPEG_PATH || 'ffmpeg', timeoutMs = 30000 } = {}) {
    return async function ffmpegThumbnail({ sourcePath, targetPath, maxSide = 480 }) {
        const side = Math.max(16, Math.trunc(Number(maxSide) || 480));
        // 逗号在 filtergraph 里是分隔符，表达式里的 min(...,iw) 必须转义；加引号让
        // ffmpeg 自己解析成 scale 的一个参数，而不是被 shell（这里没有 shell）拆开。
        const filter = `scale=w='min(${side},iw)':h=-2`;
        try {
            await execFileAsync(ffmpeg, [
                '-hide_banner', '-v', 'error', '-y',
                '-i', sourcePath,
                '-frames:v', '1',
                '-vf', filter,
                '-c:v', 'mjpeg',
                '-q:v', '3',
                // 目标文件名是 .jpg.tmp-<pid>...，没有标准扩展名：不显式指定容器，
                // ffmpeg 会拒绝猜输出格式（实测「Unable to choose an output format」）。
                '-f', 'image2',
                targetPath,
            ], {
                timeout: timeoutMs,
                windowsHide: true,
                maxBuffer: 2 * 1024 * 1024,
            });
        } catch (error) {
            const stderr = typeof error?.stderr === 'string' ? error.stderr.trim() : '';
            return { ok: false, reason: 'ffmpeg 缩略图失败：' + (stderr || error?.message || String(error)) };
        }
        try {
            const info = await stat(targetPath);
            if (info.size === 0) return { ok: false, reason: 'ffmpeg 生成的缩略图是空文件。' };
            return { ok: true, mediaType: 'image/jpeg' };
        } catch {
            return { ok: false, reason: 'ffmpeg 没有写出缩略图文件。' };
        }
    };
}

/**
 * 默认缩略图生成器：Pillow 与 ffmpeg 互补。
 *
 * - AVIF / HEIC：先 ffmpeg（Pillow 11.x 默认没有 AVIF 解码），失败再试 Pillow；
 * - 其它格式：先 Pillow（快、质量稳定），失败再试 ffmpeg（Pillow 没装时仍能出图）。
 * 两个都失败时把两边的原始原因都带回执，调用方才知道该装哪个。
 */
export function createGalleryThumbnailer({ pillow = {}, ffmpeg = {} } = {}) {
    const pillowThumbnail = createPillowThumbnailer(pillow);
    const ffmpegThumbnail = createFfmpegThumbnailer(ffmpeg);
    return async function galleryThumbnail({ sourcePath, targetPath, maxSide = 480 }) {
        const preferFfmpeg = /\.(avif|heic|heif)$/i.test(String(sourcePath ?? ''));
        const first = preferFfmpeg
            ? await ffmpegThumbnail({ sourcePath, targetPath, maxSide })
            : await pillowThumbnail({ sourcePath, targetPath, maxSide });
        if (first.ok === true) return first;
        const second = preferFfmpeg
            ? await pillowThumbnail({ sourcePath, targetPath, maxSide })
            : await ffmpegThumbnail({ sourcePath, targetPath, maxSide });
        if (second.ok === true) return second;
        return {
            ok: false,
            reason: [first.reason, second.reason].filter((line) => typeof line === 'string' && line !== '').join('；'),
        };
    };
}

/** 词法打分（纯函数，测试与检索用同一份）：查询 token 的 IDF 覆盖度，0..1。 */
export function lexicalScores(items, query) {
    const queryTokens = [...new Set(kbTokens(asText(query)))];
    const scores = new Map();
    if (queryTokens.length === 0) return scores;
    const docs = items.map((item) => ({ id: item.id, tokens: new Set(kbTokens(documentTextOf(item))) }));
    const documentFrequency = new Map();
    for (const doc of docs) {
        for (const token of doc.tokens) {
            documentFrequency.set(token, (documentFrequency.get(token) ?? 0) + 1);
        }
    }
    const total = docs.length;
    const idf = (token) => {
        const df = documentFrequency.get(token) ?? 0;
        return Math.log(1 + (total - df + 0.5) / (df + 0.5));
    };
    // 分母只算库里真有的词：查询里多带一个生词时，以前会把所有分数按比例压小，
    // 甚至让「只字未提」的图拿到非零分（df=0 的词仍在分母里）。
    const denominator = queryTokens.reduce((sum, token) => (documentFrequency.has(token) ? sum + idf(token) : sum), 0) || 1;
    for (const doc of docs) {
        let sum = 0;
        for (const token of queryTokens) {
            if (doc.tokens.has(token)) sum += idf(token);
        }
        scores.set(doc.id, Math.min(1, sum / denominator));
    }
    return scores;
}

/**
 * 标签匹配分（0..1）：用于「搜一个标签」这种最常用的动作。
 *
 * 多词查询按词分别比：以前拿整串 "傍晚 城市" 去和每个标签比，图库里没有哪个
 * 标签恰好等于整串，于是所有候选都恒得 0.6（包含关系），标签信号等于没有区分度。
 * 现在每个词各自取最佳（精确 1 / 包含 0.6），总分 = 0.6 × 命中率 + 0.4 × 精确率。
 */
export function tagScoreOf(item, query) {
    const tokens = asText(query).trim().toLowerCase().split(/\s+/).filter((token) => token !== '');
    if (tokens.length === 0) return 0;
    const tags = [
        ...(item?.manual?.tags ?? []),
        ...(item?.aesthetic?.tags ?? []),
    ].map((tag) => asText(tag).toLowerCase()).filter((tag) => tag !== '');
    let matched = 0;
    let exact = 0;
    for (const token of tokens) {
        if (tags.includes(token)) {
            matched += 1;
            exact += 1;
        } else if (tags.some((tag) => tag.includes(token) || token.includes(tag))) {
            matched += 1;
        }
    }
    if (matched === 0) return 0;
    return Math.min(1, 0.6 * (matched / tokens.length) + 0.4 * (exact / tokens.length));
}

function summarize(item, extra = {}) {
    const manual = item.manual ?? { tags: [], category: '', favorite: false, note: '' };
    const aesthetic = item.aesthetic ?? null;
    const tags = [...new Set([...(manual.tags ?? []), ...((aesthetic?.tags) ?? [])])];
    return {
        id: item.id,
        name: manual.name ?? '',
        description: cleanText(manual.description, MAX_DESCRIPTION_CHARS) || cleanText(aesthetic?.summary, SUMMARY_MAX),
        bytes: item.facts?.bytes ?? 0,
        mediaType: item.facts?.mediaType ?? '',
        ext: item.facts?.ext ?? '',
        convertedFrom: item.facts?.convertedFrom ?? '',
        width: item.facts?.width ?? null,
        height: item.facts?.height ?? null,
        addedAt: item.facts?.addedAt ?? item.createdAt ?? '',
        original: item.original ?? '',
        thumb: item.thumb ?? null,
        category: manual.category ?? '',
        folder: manual.folder ?? '',
        favorite: manual.favorite === true,
        note: manual.note ?? '',
        tags,
        manualTags: [...(manual.tags ?? [])],
        aesthetic: aesthetic === null ? null : {
            subject: aesthetic.subject ?? '',
            composition: aesthetic.composition ?? '',
            palette: [...(aesthetic.palette ?? [])],
            light: aesthetic.light ?? '',
            material: aesthetic.material ?? '',
            mood: aesthetic.mood ?? '',
            summary: aesthetic.summary ?? '',
            tags: [...(aesthetic.tags ?? [])],
            model: aesthetic.model ?? '',
            provider: aesthetic.provider ?? '',
            channel: aesthetic.channel ?? '',
            generatedAt: aesthetic.generatedAt ?? '',
            ...(Array.isArray(aesthetic.droppedFields) ? { droppedFields: [...aesthetic.droppedFields] } : {}),
        },
        ...extra,
    };
}

/**
 * 图库目录：显式 memory.galleryDir 优先，否则与知识库同级（kbDir 的兄弟目录 gallery）。
 * 与 kbRootDir 同样的收口方式，避免图库把数据写到 KB 里面。
 */
export function galleryRootDir(memoryConfig = {}, kbRoot = '') {
    const explicit = typeof memoryConfig.galleryDir === 'string' ? memoryConfig.galleryDir.trim() : '';
    if (explicit !== '') {
        // 设置页约定：相对路径相对用户主目录（与 kbDir / globalDir 同一口径），
        // 不跟着某个工作目录搬家。
        return isAbsolute(explicit) ? resolve(explicit) : resolve(homedir(), explicit);
    }
    const kb = typeof kbRoot === 'string' ? kbRoot.trim() : '';
    if (kb === '') return '';
    return join(dirname(resolve(kb)), GALLERY_DIRNAME);
}

/**
 * 同一物理图库的进程内共享状态。
 *
 * 面板长活实例、工具调用实例、不同 cwd 的实例都可能指向同一个 gallery/；
 * 如果各自缓存一份 manifest，后写者会把先写者的条目覆盖掉。这里按规范化后的
 * 物理目录共享同一份 state 与串行写链，并在每次读写前用 manifest 的
 * mtime/ctime/size/inode 判断磁盘是否被别的进程改过，改过就重读。
 */
const GALLERY_STORES = new Map();

function physicalRootKey(root) {
    const resolved = resolve(root);
    let physical = resolved;
    try {
        physical = realpathSync(resolved);
    } catch {
        try {
            physical = join(realpathSync(dirname(resolved)), basename(resolved));
        } catch {
            physical = resolved;
        }
    }
    return process.platform === 'win32' ? physical.toLowerCase() : physical;
}

function galleryStoreFor(root) {
    const key = physicalRootKey(root);
    let store = GALLERY_STORES.get(key);
    if (store === undefined) {
        store = { state: null, stamp: null, loading: null, chain: Promise.resolve(), version: 0 };
        GALLERY_STORES.set(key, store);
    }
    return store;
}

/**
 * 创建图库实例。
 *
 * @param {object} options
 * @param {string} options.root 图库目录（绝对路径；缺省为 cwd/.office/gallery）
 * @param {string} [options.cwd] 相对路径的基准与会话工作目录
 * @param {string[]} [options.roots] 允许导入图片的信任根（缺省 cwd 与图库目录）
 * @param {Function|null} [options.thumbnailer] 缩略图生成器；传 null 表示明确不生成
 * @param {Function|null} [options.jpegConverter] AVIF / HEIC 入库时转 JPEG 的转换器；传 null 表示保留原格式
 * @param {object} [options.config] 图库配置（文本向量 / 图片向量 / 视觉通道）
 */
export function createGallery(options = {}) {
    const root = resolve(options.root ?? join(process.cwd(), '.office', GALLERY_DIRNAME));
    const paths = galleryPaths(root);
    const cwd = resolve(options.cwd ?? process.cwd());
    const trustRoots = (Array.isArray(options.roots) ? options.roots : [cwd, root])
        .filter((value) => typeof value === 'string' && value !== '')
        .map((value) => resolve(value));
    const maxBytes = Number.isFinite(options.maxBytes) ? options.maxBytes : MAX_IMAGE_BYTES;
    const now = typeof options.now === 'function' ? options.now : () => new Date().toISOString();
    const fetchImpl = options.fetchImpl ?? globalThis.fetch;
    const env = options.env ?? process.env;
    const thumbnailer = options.thumbnailer === undefined
        // 默认 Pillow + ffmpeg 互补：AVIF 这类 Pillow 读不了的格式交给 ffmpeg，
        // 没有 Pillow 的机器也还能用 ffmpeg 出缩略图（第一百二十三轮）。
        ? createGalleryThumbnailer({
            pillow: options.pillow ?? {},
            ffmpeg: typeof options.ffmpeg === 'string' ? { ffmpeg: options.ffmpeg } : (options.ffmpeg ?? {}),
        })
        : options.thumbnailer;
    // 入库转 JPEG 默认用 ffmpeg；没有 ffmpeg 时转不动就保留原格式（AVIF 仍能入库，
    // 只是没有缩略图、浏览器预览也要看浏览器支不支持）。测试可传 null 保留 AVIF 语义。
    const jpegConverter = options.jpegConverter === undefined
        ? createFfmpegJpegConverter({
            ffmpeg: typeof options.ffmpeg === 'string' ? options.ffmpeg : (options.ffmpeg?.ffmpeg ?? undefined),
            ...(options.convert ?? {}),
        })
        : options.jpegConverter;
    let config = normalizeGalleryConfig(options.config ?? {});
    let lastThumbError = '';
    let state = null;
    const store = galleryStoreFor(root);
    const lockTimeoutMs = Number.isFinite(options.lockTimeoutMs)
        ? Math.max(50, Math.trunc(options.lockTimeoutMs))
        : MANIFEST_LOCK_TIMEOUT_MS;
    const lockStaleMs = Number.isFinite(options.lockStaleMs)
        ? Math.max(1000, Math.trunc(options.lockStaleMs))
        : MANIFEST_LOCK_STALE_MS;
    const lockPath = join(root, MANIFEST_LOCK_FILE);

    function adoptState(next) {
        state = next;
        return next;
    }

    async function readLockInfo() {
        try {
            const raw = await readFile(lockPath, 'utf8');
            try {
                const parsed = JSON.parse(raw);
                return parsed !== null && typeof parsed === 'object' ? parsed : { raw: raw.slice(0, 200) };
            } catch {
                return { raw: raw.slice(0, 200) };
            }
        } catch (error) {
            return error?.code === 'ENOENT' ? null : { raw: error?.message ?? String(error) };
        }
    }

    function lockTimeoutError(info) {
        const ageMs = info && typeof info.at === 'string' ? Date.now() - Date.parse(info.at) : NaN;
        const stale = Number.isFinite(ageMs) && ageMs > lockStaleMs;
        const holder = info === null
            ? '锁文件已不存在'
            : info.raw !== undefined
                ? (String(info.raw).trim() === ''
                    ? '锁文件为空（0 字节），可能是进程创建后没来得及写入就退出了'
                    : '锁文件内容不可解析：' + String(info.raw))
                : 'pid=' + String(info.pid ?? '?') + ' host=' + String(info.host ?? '?') + ' at=' + String(info.at ?? '?');
        return {
            ok: false,
            code: 'lock-timeout',
            error: '图库清单锁 ' + lockPath + ' 在 ' + lockTimeoutMs + 'ms 内没拿到（' + holder
                + (stale ? '，已超过 ' + lockStaleMs + 'ms，可能是崩溃残留' : '')
                + '）。确认没有进程在写后手动删除这个锁文件再重试；不会自动删除，避免误删仍在使用的锁。',
        };
    }

    /**
     * 跨进程 manifest 锁：open(..., 'wx') 是原子的独占创建，Windows / POSIX 都可用。
     * 只罩住本地「读最新 → 改 → 原子写」，不把云端请求包进来。
     * 锁文件残留时不自动删（避免 TOCTOU 误删活锁），超时错误里给出手动恢复路径。
     */
    async function acquireManifestLock() {
        await mkdir(root, { recursive: true });
        const deadline = Date.now() + lockTimeoutMs;
        for (;;) {
            const token = randomUUID();
            let handle = null;
            try {
                handle = await open(lockPath, 'wx');
                await handle.writeFile(JSON.stringify({
                    token,
                    pid: process.pid,
                    host: hostname(),
                    at: new Date().toISOString(),
                    kind: 'gallery-manifest',
                }));
                await handle.close();
                return { ok: true, path: lockPath, token };
            } catch (error) {
                if (handle !== null) {
                    try { await handle.close(); } catch { /* 已经关掉 */ }
                }
                // EEXIST 是正常的锁竞争；Windows 上杀毒/索引器还可能在文件刚创建或
                // 刚删除时给 EPERM/EACCES/EBUSY，这些也按瞬时竞争重试，不能直接崩掉上传。
                const retryable = error?.code === 'EEXIST'
                    || error?.code === 'EPERM'
                    || error?.code === 'EACCES'
                    || error?.code === 'EBUSY';
                if (!retryable) throw error;
                const info = await readLockInfo();
                if (Date.now() >= deadline) return lockTimeoutError(info);
                await sleep(15 + Math.floor(Math.random() * 20));
            }
        }
    }

    async function releaseManifestLock(lock) {
        let info;
        try {
            info = JSON.parse(await readFile(lock.path, 'utf8'));
        } catch {
            return;
        }
        if (info === null || typeof info !== 'object' || info.token !== lock.token) return;
        // Windows 上杀毒/索引器可能短暂占着锁文件，unlink 会 EPERM/EBUSY；重试几次，
        // 仍失败就抛给 withWriteLock 的 finally，让下一个写者按超时文案人工恢复。
        for (let attempt = 0; ; attempt += 1) {
            try {
                await unlink(lock.path);
                return;
            } catch (error) {
                if (error?.code === 'ENOENT') return;
                const retryable = error?.code === 'EPERM' || error?.code === 'EACCES' || error?.code === 'EBUSY';
                if (!retryable || attempt >= 5) throw error;
                await sleep(10 + attempt * 15);
            }
        }
    }

    function withWriteLock(fn) {
        const run = async () => {
            const lock = await acquireManifestLock();
            if (lock.ok !== true) return lock;
            try {
                return await fn();
            } finally {
                try {
                    await releaseManifestLock(lock);
                } catch {
                    // 写已经完成；释放失败会留下锁，下一个写者会超时并看到手动恢复说明。
                }
            }
        };
        const next = store.chain.then(run, run);
        store.chain = next.then(() => undefined, () => undefined);
        return next;
    }

    /** manifest 的磁盘指纹：任何一个字段变了都当外部修改，重读。 */
    async function manifestStamp() {
        try {
            const info = await stat(paths.manifest);
            return [info.mtimeMs, info.ctimeMs, info.size, info.ino].join(':');
        } catch (error) {
            if (error?.code === 'ENOENT') return 'missing';
            throw error;
        }
    }

    async function readManifestFromDisk() {
        try {
            const raw = await readFile(paths.manifest, 'utf8');
            const parsed = JSON.parse(raw);
            if (parsed === null || typeof parsed !== 'object' || parsed.items === null || typeof parsed.items !== 'object') {
                throw new Error('manifest 结构损坏（没有 items 对象）');
            }
            // 旧 manifest 没有 folders：按图片里的 folder 反推祖先，读的时候补齐，
            // 下一次写入就会把显式目录落盘。非法路径不能带进 state，否则过滤会失真。
            const folders = new Set();
            for (const value of Array.isArray(parsed.folders) ? parsed.folders : []) {
                const path = folderPathOf(value);
                if (path.ok) for (const ancestor of folderChain(path.path)) folders.add(ancestor);
            }
            for (const item of Object.values(parsed.items)) {
                if (item === null || typeof item !== 'object') continue;
                if (item.manual === null || typeof item.manual !== 'object') item.manual = {};
                const path = folderPathOf(item.manual.folder);
                item.manual.folder = path.ok ? path.path : '';
                for (const ancestor of folderChain(item.manual.folder)) folders.add(ancestor);
            }
            return {
                version: GALLERY_VERSION,
                updatedAt: asText(parsed.updatedAt),
                folders: [...folders].sort((left, right) => left.localeCompare(right, 'zh')),
                items: parsed.items,
            };
        } catch (error) {
            if (error?.code === 'ENOENT') {
                return { version: GALLERY_VERSION, updatedAt: '', folders: [], items: {} };
            }
            throw new Error('图库清单读不了：' + (error?.message ?? String(error)));
        }
    }

    async function loadState(force = false) {
        if (force) {
            // 写事务已经在跨进程锁里：必须绕过 stamp 缓存，直接从磁盘读最新一份。
            if (store.loading !== null) await store.loading.catch(() => {});
            const next = await readManifestFromDisk();
            store.state = next;
            store.stamp = await manifestStamp();
            store.version += 1;
            return adoptState(next);
        }
        for (;;) {
            const stamp = await manifestStamp();
            if (store.state !== null && store.stamp === stamp) return adoptState(store.state);
            if (store.loading !== null) {
                // 别的实例正在读；等它读完再按新指纹判断一次，避免拿到旧对象。
                await store.loading.catch(() => {});
                continue;
            }
            const expectedVersion = store.version;
            store.loading = (async () => {
                const next = await readManifestFromDisk();
                const after = await manifestStamp();
                // 读的过程中有别的实例写入（或磁盘被外部改了）：这份数据已经过期，
                // 丢掉，让循环按新指纹重读，绝不能把旧 state 盖在新 stamp 上。
                if (store.version !== expectedVersion || after !== stamp) return null;
                store.state = next;
                store.stamp = after;
                return next;
            })();
            try {
                await store.loading;
            } finally {
                store.loading = null;
            }
            // 回到循环顶部再核一次指纹：读的过程中磁盘又变了就重读。
        }
    }

    async function saveState() {
        adoptState(store.state);
        state.updatedAt = now();
        try {
            // 紧凑写，而不是 2 空格缩进：manifest 是机器读的状态文件，一万张图的
            // pretty 输出约 22 MB，每次入库都要整份重写（实测 800 ms 级）。紧凑没有
            // 信息损失，体积与 stringify 时间都少三成左右。要人读可以用 jq / node -e。
            await writeAtomic(paths.manifest, JSON.stringify(state));
        } catch (error) {
            // 写失败时内存里的 state 已经改过；不能让下一次读继续拿这份
            // 「磁盘上不存在」的快照，清掉缓存强制从磁盘重读。
            store.state = null;
            store.stamp = null;
            throw error;
        }
        store.stamp = await manifestStamp();
        store.version += 1;
    }

    async function ensureDirs() {
        await mkdir(paths.originals, { recursive: true });
        await mkdir(paths.thumbs, { recursive: true });
        await mkdir(paths.vectors, { recursive: true });
    }

    /** 把路径及其祖先登记进 manifest.folders（显式空目录靠它保留）。 */
    function addFolderState(path) {
        if (!Array.isArray(state.folders)) state.folders = [];
        const known = new Set(state.folders);
        for (const ancestor of folderChain(path)) known.add(ancestor);
        state.folders = [...known].sort((left, right) => left.localeCompare(right, 'zh'));
    }

    /**
     * 文件夹视图：显式目录与图片里的目录合并，按路径排序。
     * direct 是直属图片数，total 含所有后代；这样父目录空着也能显示，且不会
     * 因为只看图片而丢掉用户手工建的空目录。
     */
    function folderRows() {
        const known = new Set(Array.isArray(state.folders) ? state.folders : []);
        const direct = new Map();
        const total = new Map();
        for (const item of Object.values(state.items)) {
            const path = folderOf(item);
            if (path === '') continue;
            for (const ancestor of folderChain(path)) {
                known.add(ancestor);
                total.set(ancestor, (total.get(ancestor) ?? 0) + 1);
            }
            direct.set(path, (direct.get(path) ?? 0) + 1);
        }
        return [...known].sort((left, right) => left.localeCompare(right, 'zh')).map((path) => {
            const parts = path.split('/');
            return {
                path,
                name: parts[parts.length - 1],
                parent: parts.length > 1 ? parts.slice(0, -1).join('/') : '',
                depth: parts.length,
                direct: direct.get(path) ?? 0,
                total: total.get(path) ?? 0,
            };
        });
    }

    /**
     * 新建文件夹（幂等）。父目录自动补齐；路径只存 manifest，不碰磁盘目录，
     * 这样 Windows / Linux 上同一份图库的行为一致。
     */
    async function createFolder(rawPath) {
        const parsed = folderPathOf(rawPath);
        if (!parsed.ok) return { ok: false, code: 'bad-folder', error: parsed.error };
        if (parsed.path === '') {
            return { ok: false, code: 'bad-folder', error: '根目录不是可新建的文件夹；给一个非空路径。' };
        }
        const path = parsed.path;
        return withWriteLock(async () => {
            await loadState(true);
            // 图片已经归到这个路径时，目录在视图里存在但不在 manifest.folders：
            // 也算「已存在」，否则回执会把老目录说成刚建好。
            const existed = folderRows().some((entry) => entry.path === path);
            addFolderState(path);
            if (!existed) await saveState();
            return {
                ok: true,
                created: !existed,
                path,
                folder: folderRows().find((entry) => entry.path === path) ?? null,
            };
        });
    }

    /** 重命名文件夹（含所有后代与图片），拒绝移动到自己的子目录或已存在的目标。 */
    async function renameFolder(rawFrom, rawTo) {
        const from = folderPathOf(rawFrom);
        const to = folderPathOf(rawTo);
        if (!from.ok) return { ok: false, code: 'bad-folder', error: from.error };
        if (!to.ok) return { ok: false, code: 'bad-folder', error: to.error };
        if (from.path === '') return { ok: false, code: 'bad-folder', error: '要给出原来的文件夹路径。' };
        if (to.path === '') return { ok: false, code: 'bad-folder', error: '目标文件夹不能是根目录。' };
        if (from.path === to.path) return { ok: true, from: from.path, to: to.path, moved: 0, renamedFolders: 0 };
        if (to.path.startsWith(from.path + '/')) {
            return { ok: false, code: 'bad-folder', error: '不能把文件夹移动到它自己的子目录：' + from.path + ' → ' + to.path };
        }
        return withWriteLock(async () => {
            await loadState(true);
            const before = folderRows();
            const known = new Set(before.map((entry) => entry.path));
            if (!known.has(from.path) && !before.some((entry) => entry.path.startsWith(from.path + '/'))) {
                return { ok: false, code: 'folder-not-found', error: '没有这个文件夹：' + from.path };
            }
            const rewritten = (path) => (path === from.path || path.startsWith(from.path + '/'))
                ? to.path + path.slice(from.path.length)
                : path;
            if (known.has(to.path)) {
                return { ok: false, code: 'folder-exists', error: '目标文件夹已存在：' + to.path };
            }
            for (const entry of before) {
                if (entry.path !== from.path && !entry.path.startsWith(from.path + '/')) continue;
                const target = rewritten(entry.path);
                if (known.has(target)) {
                    return { ok: false, code: 'folder-exists', error: '目标位置已有同名文件夹：' + target };
                }
            }
            const folders = (Array.isArray(state.folders) ? state.folders : []).map(rewritten);
            state.folders = [...new Set(folders)].sort((left, right) => left.localeCompare(right, 'zh'));
            let moved = 0;
            let renamedFolders = 0;
            for (const item of Object.values(state.items)) {
                const path = folderOf(item);
                if (path !== from.path && !path.startsWith(from.path + '/')) continue;
                item.manual.folder = rewritten(path);
                item.updatedAt = now();
                moved += 1;
            }
            for (const entry of before) {
                if (entry.path === from.path || entry.path.startsWith(from.path + '/')) renamedFolders += 1;
            }
            addFolderState(to.path);
            await saveState();
            return { ok: true, from: from.path, to: to.path, moved, renamedFolders };
        });
    }

    /** 删除空文件夹（含其后代空目录）；还有图片时明确拒绝，绝不悄悄把图片搬走。 */
    async function removeFolder(rawPath) {
        const parsed = folderPathOf(rawPath);
        if (!parsed.ok) return { ok: false, code: 'bad-folder', error: parsed.error };
        if (parsed.path === '') return { ok: false, code: 'bad-folder', error: '要给出要删除的文件夹路径。' };
        const path = parsed.path;
        return withWriteLock(async () => {
            await loadState(true);
            const before = folderRows();
            const inSubtree = (entryPath) => entryPath === path || entryPath.startsWith(path + '/');
            if (!before.some((entry) => inSubtree(entry.path))) {
                return { ok: false, code: 'folder-not-found', error: '没有这个文件夹：' + path };
            }
            const total = before.find((entry) => entry.path === path)?.total ?? 0;
            const direct = before.find((entry) => entry.path === path)?.direct ?? 0;
            if (total > 0) {
                return {
                    ok: false,
                    code: 'folder-not-empty',
                    error: '文件夹里还有 ' + total + ' 张图（直属 ' + direct + ' 张），先把图片移到别处再删。',
                };
            }
            const removed = before.filter((entry) => inSubtree(entry.path)).length;
            state.folders = (Array.isArray(state.folders) ? state.folders : [])
                .filter((entry) => !inSubtree(entry));
            await saveState();
            return { ok: true, path, removedFolders: removed };
        });
    }

    async function listFolders() {
        await loadState();
        return { ok: true, folders: folderRows() };
    }

    async function realRoots() {
        const out = [];
        for (const value of [...trustRoots, root]) {
            try {
                out.push(await realpath(value));
            } catch {
                out.push(value);
            }
        }
        return [...new Set(out.map((value) => resolve(value)))];
    }

    async function resolveTrusted(inputPath) {
        const shown = asText(inputPath).trim();
        if (shown === '') return { ok: false, code: 'bad-path', error: '要给出图片路径。' };
        const absolute = isAbsolute(shown) ? resolve(shown) : resolve(cwd, shown);
        let real;
        try {
            real = await realpath(absolute);
        } catch (error) {
            return {
                ok: false,
                code: error?.code === 'ENOENT' ? 'not-found' : 'unreadable',
                error: '读不到这个文件：' + (error?.message ?? String(error)),
            };
        }
        const trusted = await realRoots();
        if (!trusted.some((value) => isInside(value, real))) {
            return {
                ok: false,
                code: 'outside-root',
                error: '只接受会话工作目录、知识库目录或图库目录内的图片；这个路径在信任边界外：' + real,
                roots: trusted,
            };
        }
        let info;
        try {
            info = await stat(real);
        } catch (error) {
            return { ok: false, code: 'unreadable', error: '读不到文件状态：' + (error?.message ?? String(error)) };
        }
        if (!info.isFile()) return { ok: false, code: 'not-file', error: '不是普通文件。' };
        if (info.size === 0) return { ok: false, code: 'empty', error: '文件是空的（0 字节）。' };
        if (info.size > maxBytes) {
            return { ok: false, code: 'too-large', error: '图片 ' + info.size + ' 字节，超过上限 ' + maxBytes + ' 字节。' };
        }
        return { ok: true, path: real, bytes: info.size, roots: trusted };
    }

    async function makeThumb(sourcePath, targetPath) {
        if (typeof thumbnailer !== 'function') {
            return { ok: false, reason: '没有配置缩略图生成器（Pillow 不可用）。' };
        }
        try {
            const out = await thumbnailer({ sourcePath, targetPath, maxSide: 480 });
            if (out?.ok === true) {
                return { ok: true, mediaType: out.mediaType ?? 'image/jpeg' };
            }
            return { ok: false, reason: out?.reason ?? '缩略图生成器没有返回成功。' };
        } catch (error) {
            return { ok: false, reason: '缩略图生成失败：' + (error?.message ?? String(error)) };
        }
    }

    function sanitizeOrigin(raw) {
        const source = raw !== null && typeof raw === 'object' && !Array.isArray(raw) ? raw : {};
        const origin = { kind: cleanText(source.kind, 16) || 'unknown' };
        if (cleanText(source.path, 1024) !== '') origin.path = cleanText(source.path, 1024);
        if (cleanText(source.url, 2048) !== '') origin.url = cleanText(source.url, 2048);
        if (cleanText(source.label, 160) !== '') origin.label = cleanText(source.label, 160);
        return origin;
    }

    async function addBytes(inputBytes, meta = {}) {
        const bytes = Buffer.isBuffer(inputBytes) ? inputBytes : Buffer.from(inputBytes ?? []);
        if (bytes.length === 0) return { ok: false, code: 'empty', error: '图片是空的（0 字节）。' };
        if (bytes.length > maxBytes) {
            return { ok: false, code: 'too-large', error: '图片 ' + bytes.length + ' 字节，超过上限 ' + maxBytes + ' 字节。' };
        }
        const sniffed = sniffImageBytes(bytes);
        if (sniffed === undefined) {
            // 认得出是 HEIC/HEIF 的要有专门的原因：笼统说「不是位图」会让人以为文件坏了。
            const refused = sniffUnsupportedImage(bytes);
            return {
                ok: false,
                code: 'unsupported',
                error: refused === undefined
                    ? '不是认得的位图（只按魔数认 PNG / JPEG / GIF / WebP / AVIF；SVG、TIFF、BMP 不入库）。'
                    : refused.reason,
            };
        }
        let width = Number.isFinite(sniffed.width) ? sniffed.width : null;
        let height = Number.isFinite(sniffed.height) ? sniffed.height : null;
        if (width !== null && height !== null && width * height > MAX_PIXELS) {
            return {
                ok: false,
                code: 'too-many-pixels',
                error: '图片解码后 ' + width + '×' + height + ' 像素，超过上限 ' + MAX_PIXELS + ' 像素。',
            };
        }
        const folder = folderPathOf(meta.folder);
        if (!folder.ok) return { ok: false, code: 'bad-folder', error: folder.error };
        const sha = hashBytes(bytes);
        const thumbRel = 'thumbs/' + sha + '.jpg';
        // 先查重再生成缩略图：内容哈希一样的图必然已入库，白做一次缩略图在 1 万张
        // 的图库里实测白付 587 ms（缩略图要落盘、可能要拉起 Pillow 进程）。
        // 锁内仍会再查一次：两个进程同时传同一张时，这里的读可能还没看到对方。
        let looksDuplicate = false;
        try {
            await loadState();
            looksDuplicate = state.items[sha] !== undefined;
        } catch {
            // 预检失败不影响入库：真正的一致性检查在写锁里。
        }
        if (looksDuplicate) {
            // 命中预检也走一次写锁：锁被别的进程占着时，口径必须与写入路径一致
            // （返回 lock-timeout，路由层给 503），而不是「反正没写，直接 200」。
            const graceful = await withWriteLock(async () => {
                await loadState(true);
                const existing = state.items[sha];
                if (existing === undefined) return null;
                return {
                    ok: true,
                    added: false,
                    duplicate: true,
                    item: summarize(existing),
                    note: '同内容图片已存在（内容哈希相同），没有重复保存。',
                };
            });
            // null = 拿锁后它已经不在了（另一个进程刚删掉）；落回正常入库流程。
            if (graceful !== null) return graceful;
        }
        const tempSuffix = process.pid + '-' + randomUUID();
        // 临时文件统一登记：转换源 / 转换产物 / 缩略图源 / 缩略图产物都要清，
        // 缩略图改名成功后原路径已不存在，unlink 失败可以忽略。
        const tempPaths = [];
        const cleanupTemps = async () => {
            for (const tempPath of tempPaths) {
                try {
                    await unlink(tempPath);
                } catch {
                    // 临时文件可能已经不存在，或已经 rename 成正式缩略图。
                }
            }
        };
        let sourceTmp = '';
        const thumbTmp = join(paths.thumbs, sha + '.jpg.tmp-' + tempSuffix);
        tempPaths.push(thumbTmp);
        let finalBytes = bytes;
        let finalSniff = sniffed;
        let convertedFrom = '';
        let originalRel = 'originals/' + sha + '.' + sniffed.ext;
        let thumb = { ok: false, reason: '没有配置缩略图生成器（Pillow 不可用）。' };
        try {
            await ensureDirs();
            // AVIF 入库即转 JPEG：浏览器、Pillow、视觉端点都只面对 JPEG，后续
            // 缩略图与以图搜图不会再因为「Pillow 没有 AVIF 解码」掉一条腿。
            // 转不动（没装 ffmpeg / 文件损坏）就保留 AVIF 入库，绝不因为转格式失败而拒收。
            if (sniffed.ext === 'avif' && typeof jpegConverter === 'function') {
                const convertSource = join(root, '.convert-source-' + sha + '-' + tempSuffix + '.avif');
                const convertTarget = join(root, '.convert-target-' + sha + '-' + tempSuffix + '.jpg');
                tempPaths.push(convertSource, convertTarget);
                try {
                    await writeFile(convertSource, bytes);
                    const converted = await jpegConverter({ sourcePath: convertSource, targetPath: convertTarget });
                    if (converted?.ok === true) {
                        const jpegBytes = await readFile(convertTarget);
                        const jpegSniff = sniffImageBytes(jpegBytes);
                        if (jpegSniff !== undefined && jpegSniff.mime === 'image/jpeg' && jpegBytes.length <= maxBytes) {
                            finalBytes = jpegBytes;
                            finalSniff = jpegSniff;
                            convertedFrom = sniffed.mime;
                        }
                    }
                } catch {
                    // 保留 AVIF：入库成功比格式统一更重要，回执里 thumb 失败会说明原因。
                }
            }
            width = Number.isFinite(finalSniff.width) ? finalSniff.width : null;
            height = Number.isFinite(finalSniff.height) ? finalSniff.height : null;
            if (width !== null && height !== null && width * height > MAX_PIXELS) {
                const reason = '图片解码后 ' + width + '×' + height + ' 像素，超过上限 ' + MAX_PIXELS + ' 像素。';
                await cleanupTemps();
                return { ok: false, code: 'too-many-pixels', error: reason };
            }
            originalRel = 'originals/' + sha + '.' + finalSniff.ext;
            sourceTmp = join(root, '.thumb-source-' + sha + '-' + tempSuffix + '.' + finalSniff.ext);
            tempPaths.push(sourceTmp);
            if (typeof thumbnailer === 'function') {
                await writeFile(sourceTmp, finalBytes);
                // 缩略图生成可能很慢（Pillow 默认上限 30s），必须在 manifest 锁外做，
                // 否则会占着跨进程锁让别的上传等到 lock-timeout。
                thumb = await makeThumb(sourceTmp, thumbTmp);
                if (!thumb.ok) lastThumbError = thumb.reason;
            }
        } catch (error) {
            thumb = { ok: false, reason: '缩略图准备失败：' + (error?.message ?? String(error)) };
            lastThumbError = thumb.reason;
        }
        try {
            return await withWriteLock(async () => {
                await loadState(true);
                await ensureDirs();
                const existing = state.items[sha];
                if (existing !== undefined) {
                    await cleanupTemps();
                    return {
                        ok: true,
                        added: false,
                        duplicate: true,
                        item: summarize(existing),
                        note: '同内容图片已存在（内容哈希相同），没有重复保存。',
                    };
                }
                try {
                    await writeAtomic(join(root, originalRel), finalBytes);
                } catch (error) {
                    await cleanupTemps();
                    return {
                        ok: false,
                        code: 'write-failed',
                        error: '写原图失败：' + (error?.message ?? String(error)),
                    };
                }
                let thumbStored = false;
                if (thumb.ok) {
                    try {
                        await renameWithRetry(thumbTmp, join(root, thumbRel));
                        thumbStored = true;
                    } catch (error) {
                        lastThumbError = '缩略图落盘失败：' + (error?.message ?? String(error));
                    }
                }
                const item = {
                    id: sha,
                    version: GALLERY_VERSION,
                    facts: {
                        sha256: sha,
                        bytes: finalBytes.length,
                        mediaType: finalSniff.mime,
                        ext: finalSniff.ext,
                        width,
                        height,
                        addedAt: now(),
                        origin: sanitizeOrigin(meta.origin),
                        ...(convertedFrom === '' ? {} : { convertedFrom }),
                    },
                    original: originalRel,
                    thumb: thumbStored ? thumbRel : null,
                    aesthetic: null,
                    manual: {
                        name: cleanText(meta.name, MAX_NAME_CHARS),
                        description: cleanText(meta.description, MAX_DESCRIPTION_CHARS),
                        tags: normalizeTags(meta.tags),
                        category: cleanText(meta.category, MAX_CATEGORY_CHARS),
                        folder: folder.path,
                        favorite: meta.favorite === true,
                        note: cleanText(meta.note, MAX_NOTE_CHARS),
                    },
                    createdAt: now(),
                    updatedAt: now(),
                };
                state.items[sha] = item;
                addFolderState(folder.path);
                await saveState();
                return {
                    ok: true,
                    added: true,
                    duplicate: false,
                    item: summarize(item),
                    ...(thumbStored ? {} : { thumb: { ok: false, reason: lastThumbError || thumb.reason } }),
                };
            });
        } finally {
            await cleanupTemps();
        }
    }

    async function addFromPath(inputPath, meta = {}) {
        const resolved = await resolveTrusted(inputPath);
        if (!resolved.ok) return resolved;
        let bytes;
        try {
            bytes = await readFile(resolved.path);
        } catch (error) {
            return { ok: false, code: 'unreadable', error: '读不到这个文件：' + (error?.message ?? String(error)) };
        }
        if (bytes.length > maxBytes) {
            return { ok: false, code: 'too-large', error: '图片 ' + bytes.length + ' 字节，超过上限 ' + maxBytes + ' 字节。' };
        }
        return addBytes(bytes, {
            ...meta,
            name: cleanText(meta.name, MAX_NAME_CHARS) || basename(resolved.path),
            origin: { ...(meta.origin ?? {}), kind: 'file', path: resolved.path },
        });
    }

    async function get(id) {
        const key = asText(id).trim().toLowerCase();
        if (!/^[0-9a-f]{64}$/.test(key)) return null;
        await loadState();
        return state.items[key] ?? null;
    }

    function matchesFilters(item, filter = {}) {
        const folder = folderFilterOf(filter);
        // 非法路径（比如 ..）不能退化成「不过滤」，否则越界语义会变成全库。
        if (folder === null) return false;
        if (folder !== '' && folderOf(item) !== folder) return false;
        const wanted = normalizeTags(filter.tags ?? []);
        if (wanted.length > 0) {
            const owned = new Set([
                ...(item.manual?.tags ?? []),
                ...(item.aesthetic?.tags ?? []),
            ].map((tag) => asText(tag).toLowerCase()));
            if (!wanted.every((tag) => owned.has(tag.toLowerCase()))) return false;
        }
        if (cleanText(filter.category, MAX_CATEGORY_CHARS) !== '') {
            if ((item.manual?.category ?? '') !== cleanText(filter.category, MAX_CATEGORY_CHARS)) return false;
        }
        if (filter.favorite === true && item.manual?.favorite !== true) return false;
        if (filter.hasAesthetic === true && item.aesthetic === null) return false;
        return true;
    }

    async function list(filter = {}) {
        await loadState();
        const items = Object.values(state.items).filter((item) => matchesFilters(item, filter));
        items.sort((left, right) => asText(right.facts?.addedAt).localeCompare(asText(left.facts?.addedAt)));
        const limit = Number.isFinite(filter.limit) ? Math.min(500, Math.max(1, Math.trunc(filter.limit))) : 200;
        const wanted = Number.isFinite(filter.offset) ? Math.max(0, Math.trunc(filter.offset)) : 0;
        // 删掉末页最后一张后 offset 可能越界：像 KB 分页一样回拉到最后一个合法页，
        // 否则界面上会变成「共 N 张但这一页空白」。
        const maxOffset = items.length === 0 ? 0 : Math.floor((items.length - 1) / limit) * limit;
        const offset = Math.min(wanted, maxOffset);
        return {
            ok: true,
            total: items.length,
            offset,
            limit,
            items: items.slice(offset, offset + limit).map((item) => summarize(item)),
        };
    }

    async function updateManual(id, patch = {}) {
        let nextFolder;
        if (patch.folder !== undefined) {
            const parsed = folderPathOf(patch.folder);
            if (!parsed.ok) return { ok: false, code: 'bad-folder', error: parsed.error };
            nextFolder = parsed.path;
        }
        const item = await get(id);
        if (item === null) return { ok: false, code: 'not-found', error: '图库里没有这张图。' };
        return withWriteLock(async () => {
            await loadState(true);
            const current = state.items[item.id];
            if (current === undefined) return { ok: false, code: 'not-found', error: '图库里没有这张图。' };
            const manual = current.manual ?? { tags: [], category: '', favorite: false, note: '' };
            let tags = [...(manual.tags ?? [])];
            if (patch.tags !== undefined) tags = normalizeTags(patch.tags);
            if (Array.isArray(patch.addTags)) tags = normalizeTags([...tags, ...patch.addTags]);
            if (Array.isArray(patch.removeTags)) {
                const remove = new Set(normalizeTags(patch.removeTags).map((tag) => tag.toLowerCase()));
                tags = tags.filter((tag) => !remove.has(tag.toLowerCase()));
            }
            current.manual = {
                name: patch.name !== undefined ? cleanText(patch.name, MAX_NAME_CHARS) : (manual.name ?? ''),
                description: patch.description !== undefined ? cleanText(patch.description, MAX_DESCRIPTION_CHARS) : (manual.description ?? ''),
                tags,
                category: patch.category !== undefined ? cleanText(patch.category, MAX_CATEGORY_CHARS) : (manual.category ?? ''),
                folder: nextFolder !== undefined ? nextFolder : folderOf(current),
                favorite: patch.favorite !== undefined ? patch.favorite === true : manual.favorite === true,
                note: patch.note !== undefined ? cleanText(patch.note, MAX_NOTE_CHARS) : (manual.note ?? ''),
            };
            addFolderState(current.manual.folder);
            current.updatedAt = now();
            await saveState();
            return { ok: true, item: summarize(current) };
        });
    }

    async function setAesthetic(id, raw, meta = {}) {
        const item = await get(id);
        if (item === null) return { ok: false, code: 'not-found', error: '图库里没有这张图。' };
        return withWriteLock(async () => {
            await loadState(true);
            const current = state.items[item.id];
            if (current === undefined) return { ok: false, code: 'not-found', error: '图库里没有这张图。' };
            current.aesthetic = raw === null ? null : normalizeAesthetic(raw, meta);
            // 重新生成视觉描述时，清掉用户上一次的改写，否则界面上永远显示旧文本。
            if (meta.resetManualDescription === true) current.manual = { ...(current.manual ?? {}), description: '' };
            current.updatedAt = now();
            await saveState();
            return { ok: true, item: summarize(current) };
        });
    }

    async function remove(id) {
        const item = await get(id);
        if (item === null) return { ok: false, code: 'not-found', error: '图库里没有这张图。' };
        return withWriteLock(async () => {
            await loadState(true);
            delete state.items[item.id];
            await saveState();
            const targets = [join(root, item.original)];
            if (item.thumb !== null) targets.push(join(root, item.thumb));
            for (const target of targets) {
                try { await unlink(target); } catch { /* 文件可能已不在 */ }
            }
            try {
                for (const kind of ['text', 'image']) {
                    const base = join(paths.vectors, kind);
                    const keys = await readdir(base).catch(() => []);
                    for (const key of keys) {
                        try { await unlink(join(base, key, item.id + '.json')); } catch { /* 没有这个向量 */ }
                    }
                }
            } catch { /* 向量目录可能还没建 */ }
            dropCachedVectors(item.id);
            return { ok: true, removed: item.id };
        });
    }

    async function vectorPath(kind, key, id) {
        return join(paths.vectors, kind, key, id + '.json');
    }

    /**
     * 向量小文件的进程内缓存。
     *
     * 检索要按候选逐张读 vectors/<kind>/<key>/<id>.json：一次查 300 张、两路向量就是
     * 600 次 JSON 读盘（实测单次检索 600–700 ms，几乎全耗在这里）。向量是**派生缓存**，
     * 模型/维度/正文哈希任一变化都会换 key 或写明 hash，读旧值不会算错；写入口
     * （writeVector / remove）会同步刷新，因此进程内缓存没有陈旧窗口。
     * 上限按条数控制（宽 4096），命中即前移（LRU），避免图库很大时把内存吃满。
     */
    // 缓存键必须带 root：同一个进程里可能有多个图库实例（测试、不同工作区），
    // 内容相同的图会得到同一个 id，不带 root 就会把另一个库的向量当自己的。
    function vectorCacheKey(kind, key, id) {
        return root + '\u0000' + kind + '\u0000' + key + '\u0000' + id;
    }

    async function readVector(kind, key, id) {
        const cacheKey = vectorCacheKey(kind, key, id);
        if (VECTOR_CACHE.has(cacheKey)) {
            const hit = VECTOR_CACHE.get(cacheKey);
            VECTOR_CACHE.delete(cacheKey);
            VECTOR_CACHE.set(cacheKey, hit);
            return hit;
        }
        let value = null;
        try {
            value = JSON.parse(await readFile(await vectorPath(kind, key, id), 'utf8'));
        } catch {
            value = null;
        }
        cacheVector(cacheKey, value);
        return value;
    }

    async function writeVector(kind, key, id, payload) {
        await writeAtomic(await vectorPath(kind, key, id), JSON.stringify(payload));
        cacheVector(vectorCacheKey(kind, key, id), payload);
    }

    /** 一次检索要读成百上千份向量：并发读盘（上限 32）比逐个 await 快一个量级。 */
    async function readVectors(kind, key, items) {
        const out = new Array(items.length);
        let at = 0;
        const workers = new Array(Math.min(32, items.length)).fill(null).map(async () => {
            for (;;) {
                const index = at;
                at += 1;
                if (index >= items.length) return;
                out[index] = await readVector(kind, key, items[index].id);
            }
        });
        await Promise.all(workers);
        return out;
    }

    function cacheVector(cacheKey, value) {
        if (VECTOR_CACHE.has(cacheKey)) VECTOR_CACHE.delete(cacheKey);
        VECTOR_CACHE.set(cacheKey, value);
        while (VECTOR_CACHE.size > VECTOR_CACHE_MAX) VECTOR_CACHE.delete(VECTOR_CACHE.keys().next().value);
    }

    /** 图片被删/重写：把它在所有空间里的缓存条目一并丢掉。 */
    function dropCachedVectors(id) {
        const suffix = '\u0000' + id;
        for (const key of [...VECTOR_CACHE.keys()]) {
            if (key.endsWith(suffix)) VECTOR_CACHE.delete(key);
        }
    }

    async function readProbe() {
        try {
            return JSON.parse(await readFile(join(paths.vectors, 'probe-' + imageSpaceKey(config.imageEmbedding) + '.json'), 'utf8'));
        } catch {
            return null;
        }
    }

    function probeFile() {
        return join(paths.vectors, 'probe-' + imageSpaceKey(config.imageEmbedding) + '.json');
    }

    async function probeImage(options = {}) {
        if (options.allowUpload !== true) {
            return {
                ok: false,
                code: 'needs-confirmation',
                error: '探针会向多模态端点发送一条文本和一个 1×1 图片（可能计费）。确认后传 allowUpload:true。',
            };
        }
        const ready = imageEmbeddingReady(config.imageEmbedding);
        if (!ready.ok) return { ok: false, code: ready.code, error: ready.error };
        const embedder = createImageEmbedder(config.imageEmbedding, { fetchImpl, env });
        const result = await probeImageEmbedding(embedder, { signal: options.signal });
        const prior = await readProbe();
        if (result.ok !== true && prior !== null && prior.ok === true) {
            // 一次网络抖动不能把上次成功的探针抹掉：保留成功结果，只把这次错误
            // 作为 stale/lastError 带回去，检索继续按已验证的同维空间工作。
            return { ...prior, stale: true, lastError: result.error ?? '这次探针失败。' };
        }
        const payload = {
            ...result,
            provider: embedder.provider,
            model: embedder.model,
            baseURL: embedder.baseURL,
            space: imageSpaceKey(config.imageEmbedding),
            at: now(),
        };
        await writeAtomic(probeFile(), JSON.stringify(payload, null, 2));
        return payload;
    }

    async function ensureTextVectors(items, { force = false, signal, allowUpload = false } = {}) {
        const textConfig = config.textEmbedding;
        if (textConfig.mode === 'off') {
            return { ok: false, code: 'disabled', error: '文本向量在设置里关掉了。', written: 0, skipped: 0 };
        }
        const remoteConfigured = canUseRemoteEmbedding(textConfig);
        // 远端文本向量也发文本：描述、标签，索引时还有正文摘要。配置了端点不等于
        // 同意每次把内容发出去；未显式 allowUpload 时退回本地哈希向量，零请求。
        const localOnly = !remoteConfigured || allowUpload !== true;
        const effectiveConfig = remoteConfigured && localOnly ? { ...textConfig, mode: 'local' } : textConfig;
        const modelHint = localOnly ? LOCAL_EMBEDDING_MODEL : textConfig.model;
        const dimHint = textConfig.dimensions || (localOnly ? 256 : 0);
        const knownKey = modelHint !== '' && dimHint > 0 ? textVectorKey(modelHint, dimHint) : null;
        const work = [];
        let skipped = 0;
        // 校验缓存也走并发批量读：2000 张图逐个 await readVector 实测 1701 ms，
        // 批量读（32 个 worker）只要 237 ms。
        const cachedAll = !force && knownKey !== null ? await readVectors('text', knownKey, items) : null;
        for (let at = 0; at < items.length; at += 1) {
            const item = items[at];
            const text = documentTextOf(item);
            if (text === '') {
                skipped += 1;
                continue;
            }
            const textHash = sha256Hex(text);
            const cached = cachedAll === null ? null : cachedAll[at];
            if (cached !== null && cached.textHash === textHash && cached.vector?.length === dimHint) continue;
            work.push({ item, text, textHash });
        }
        if (work.length === 0) {
            return {
                ok: true,
                written: 0,
                skipped,
                model: modelHint || (localOnly ? LOCAL_EMBEDDING_MODEL : ''),
                dim: dimHint,
                mode: localOnly ? 'local' : 'remote',
                degraded: false,
                error: '',
                note: remoteConfigured && localOnly ? '远端文本向量需要显式 allowUpload:true；这次用本地哈希向量，没有联网。' : '',
            };
        }
        const batchSize = textConfig.batchSize;
        let written = 0;
        let lastModel = '';
        let lastDim = 0;
        let mode = localOnly ? 'local' : 'remote';
        let degraded = false;
        let firstError = '';
        for (let start = 0; start < work.length; start += batchSize) {
            const batch = work.slice(start, start + batchSize);
            const result = await embedTexts({
                texts: batch.map((entry) => entry.text),
                config: effectiveConfig,
                fetchImpl,
                signal,
            });
            if (!result.ok) {
                return {
                    ok: false,
                    code: 'embedding-failed',
                    error: result.error,
                    written,
                    skipped,
                    model: result.model,
                    dim: 0,
                    mode: result.mode,
                    degraded: true,
                };
            }
            lastModel = result.model;
            lastDim = result.vectors[0]?.length ?? 0;
            mode = result.mode;
            degraded = degraded || result.degraded === true;
            if (firstError === '' && result.error !== '') firstError = result.error;
            if (lastDim === 0) {
                return { ok: false, code: 'empty-vector', error: 'embedding 返回了空向量，没有写缓存。', written, skipped };
            }
            const key = textVectorKey(lastModel, lastDim);
            for (let index = 0; index < batch.length; index += 1) {
                const vector = result.vectors[index];
                if (!vector || vector.length !== lastDim) continue;
                await writeVector('text', key, batch[index].item.id, {
                    kind: 'text',
                    model: lastModel,
                    dim: lastDim,
                    key,
                    textHash: batch[index].textHash,
                    vector: [...vector],
                    createdAt: now(),
                });
                written += 1;
            }
        }
        return {
            ok: true,
            written,
            skipped,
            model: lastModel,
            dim: lastDim,
            mode,
            degraded,
            error: firstError,
            note: remoteConfigured && localOnly
                ? '远端文本向量需要显式 allowUpload:true；这次用本地哈希向量，没有联网。'
                : degraded
                    ? '远端文本 embedding 不可用，已用本地哈希向量（只补字面召回，不是语义模型）。'
                    : '',
        };
    }

    /**
     * 选一张能发给当前多模态通道的图：原图超限时改用缩略图（同一通道统一预处理），
     * 没有缩略图就明确失败，绝不静默截断或把超大图硬发出去。
     */
    async function embeddingImageInput(item, cfg) {
        const limits = cfg.provider === 'voyage'
            ? IMAGE_EMBED_LIMITS.voyage
            : cfg.provider === 'cohere'
                ? IMAGE_EMBED_LIMITS.cohere
                : { bytes: maxBytes };
        let bytes;
        try {
            bytes = await readFile(join(root, item.original));
        } catch {
            return { ok: false, error: '原图读不到，没有生成图片向量。' };
        }
        const width = item.facts?.width;
        const height = item.facts?.height;
        const mediaType = String(item.facts?.mediaType || 'image/png');
        const mediaSafe = modelImageMediaSafe(mediaType);
        const tooManyPixels = Number.isFinite(limits.pixels) && Number.isFinite(width) && Number.isFinite(height)
            && width * height > limits.pixels;
        if (mediaSafe && bytes.length <= limits.bytes && !tooManyPixels) {
            return { ok: true, image: { bytes, mediaType } };
        }
        if (typeof item.thumb === 'string' && item.thumb !== '') {
            try {
                const thumb = await readFile(join(root, item.thumb));
                if (thumb.length <= limits.bytes) {
                    return { ok: true, image: { bytes: thumb, mediaType: 'image/jpeg' }, downscaled: true };
                }
            } catch {
                // 缩略图读不到就按下面的明确失败处理。
            }
        }
        const why = !mediaSafe
            ? '格式 ' + mediaType + ' 不在当前通道接受的 PNG / JPEG / WebP 里'
            : tooManyPixels
                ? '像素 ' + width + '×' + height + ' 超过当前通道上限 ' + limits.pixels
                : bytes.length + ' 字节超过当前通道单图上限 ' + limits.bytes;
        return {
            ok: false,
            error: '这张图' + why + '，且没有可用缩略图可降采样；没有生成图片向量。',
        };
    }

    async function ensureImageVectors(items, { force = false, allowUpload = false, signal } = {}) {
        const ready = imageEmbeddingReady(config.imageEmbedding);
        if (!ready.ok) {
            return {
                ok: false,
                code: 'unconfigured',
                error: ready.error + ' 图片向量没有生成；图文对齐检索会明确跳过，不会拿文本向量代替。',
                written: 0,
            };
        }
        if (allowUpload !== true) {
            return {
                ok: false,
                code: 'needs-confirmation',
                error: '把图片发给多模态 embedding 端点会联网（可能计费）。确认后传 allowUpload:true。',
                written: 0,
            };
        }
        const probe = await readProbe();
        if (probe === null || probe.ok !== true) {
            return {
                ok: false,
                code: 'not-probed',
                error: '多模态端点还没通过探针（文本与图片必须同维）。先跑 probe，再向量化。',
                written: 0,
            };
        }
        const cfg = config.imageEmbedding;
        const embedder = createImageEmbedder(cfg, { fetchImpl, env });
        const key = imageVectorKey(cfg, probe.dim);
        const work = [];
        for (const item of items) {
            if (!force) {
                const cached = await readVector('image', key, item.id);
                if (cached !== null && cached.dim === probe.dim && cached.vector?.length === probe.dim) continue;
            }
            work.push(item);
        }
        if (work.length === 0) {
            return { ok: true, written: 0, dim: probe.dim, provider: cfg.provider, model: cfg.model, error: '' };
        }
        const pending = [];
        let skipped = 0;
        let firstSkipReason = '';
        for (const item of work) {
            const input = await embeddingImageInput(item, cfg);
            if (!input.ok) {
                skipped += 1;
                if (firstSkipReason === '') firstSkipReason = input.error;
                continue;
            }
            pending.push({ item, image: input.image });
        }
        const skipNote = skipped > 0
            ? '有 ' + skipped + ' 张图未向量化：' + (firstSkipReason || '超过当前通道限制')
            : '';
        if (pending.length === 0) {
            return {
                ok: true,
                written: 0,
                skipped,
                dim: probe.dim,
                provider: cfg.provider,
                model: cfg.model,
                error: skipNote,
            };
        }
        let written = 0;
        const requestMaxBytes = Number.isFinite(IMAGE_EMBED_LIMITS[cfg.provider]?.requestBytes)
            ? IMAGE_EMBED_LIMITS[cfg.provider].requestBytes
            : Number.POSITIVE_INFINITY;
        let cursor = 0;
        while (cursor < pending.length) {
            const batch = [];
            let batchBytes = 0;
            while (cursor < pending.length && batch.length < cfg.batchSize) {
                const entry = pending[cursor];
                if (batch.length > 0 && batchBytes + entry.image.bytes.length > requestMaxBytes) break;
                batch.push(entry);
                batchBytes += entry.image.bytes.length;
                cursor += 1;
            }
            if (batch.length === 0) {
                cursor += 1;
                continue;
            }
            const result = await embedder.embedImages(batch.map((entry) => entry.image), { inputType: 'document', signal });
            if (!result.ok) {
                return { ok: false, code: 'embedding-failed', error: result.error, written, skipped, dim: probe.dim, provider: cfg.provider, model: cfg.model };
            }
            if (result.dim !== probe.dim) {
                return {
                    ok: false,
                    code: 'dim-mismatch',
                    error: '端点这次返回 ' + result.dim + ' 维，探针是 ' + probe.dim + ' 维；没有写缓存。',
                    written,
                    skipped,
                };
            }
            for (let index = 0; index < batch.length; index += 1) {
                const item = batch[index].item;
                const vector = result.vectors[index];
                if (!vector) continue;
                await writeVector('image', key, item.id, {
                    kind: 'image',
                    provider: cfg.provider,
                    model: cfg.model,
                    dim: probe.dim,
                    key,
                    space: imageSpaceKey(cfg),
                    vector: [...vector],
                    createdAt: now(),
                });
                written += 1;
            }
        }
        return {
            ok: true,
            written,
            skipped,
            dim: probe.dim,
            provider: cfg.provider,
            model: cfg.model,
            error: skipNote,
        };
    }

    async function ensureVectors(options = {}) {
        await loadState();
        const ids = Array.isArray(options.ids) ? options.ids.map((id) => asText(id).toLowerCase()) : [];
        const items = ids.length > 0
            ? ids.map((id) => state.items[id]).filter(Boolean)
            : Object.values(state.items);
        const report = { ok: true, items: items.length, text: null, image: null };
        if (options.text !== false) report.text = await ensureTextVectors(items, options);
        if (options.image === true) report.image = await ensureImageVectors(items, options);
        report.ok = (report.text?.ok ?? true) && (report.image?.ok ?? true);
        return report;
    }

    async function describeItem(id, options = {}) {
        const item = await get(id);
        if (item === null) return { ok: false, code: 'not-found', error: '图库里没有这张图。' };
        if (options.allowUpload !== true) {
            return {
                ok: false,
                code: 'needs-confirmation',
                error: '会把这张图发给视觉模型（可能产生云端费用）。确认后才上传：传 allowUpload:true。',
                vision: { channel: config.vision.channel, model: config.vision.model, provider: config.vision.provider },
            };
        }
        const ready = visionReady(config.vision);
        if (!ready.ok) return { ok: false, code: ready.code, error: ready.error };
        const originalMedia = String(item.facts.mediaType || '');
        let bytes;
        let mediaType = originalMedia;
        let viaThumb = false;
        try {
            if (modelImageMediaSafe(originalMedia)) {
                bytes = await readFile(join(root, item.original));
            } else if (typeof item.thumb === 'string' && item.thumb !== '') {
                // AVIF / BMP / ICO 这类原图很多视觉端点不收：有 JPEG 缩略图就用缩略图，
                // 既避免一次注定失败的调用，也不让「图片已入库」变成「永远没有描述」。
                bytes = await readFile(join(root, item.thumb));
                mediaType = 'image/jpeg';
                viaThumb = true;
            } else {
                return {
                    ok: false,
                    code: 'unsupported-media',
                    error: '这张图是 ' + (originalMedia || '未知格式') + '，视觉模型通常只收 PNG / JPEG / WebP；本机也没有能转出 JPEG 缩略图的解码器（Pillow 与 ffmpeg 都读不了这个格式）。先转成 JPEG 再上传，或安装 ffmpeg / 给 Pillow 装对应插件。',
                };
            }
        } catch (error) {
            return { ok: false, code: 'unreadable', error: (viaThumb ? '缩略图读不到：' : '原图读不到：') + (error?.message ?? String(error)) };
        }
        const result = await describeImage({
            config: config.vision,
            bytes,
            mediaType,
            host: options.host ?? null,
            fetchImpl,
            env,
            signal: options.signal,
        });
        if (!result.ok) {
            return { ok: false, code: result.code ?? 'vision-failed', error: result.error };
        }
        const parsed = parseAestheticJson(result.text);
        if (!parsed.ok) {
            return {
                ok: false,
                code: 'bad-output',
                error: parsed.error,
                preview: parsed.preview,
                note: '模型原始输出没有写进图库，避免把不可解析的内容当描述。',
            };
        }
        const stored = await setAesthetic(item.id, parsed.value, {
            resetManualDescription: true,
            channel: result.channel,
            provider: result.provider,
            model: result.model,
            promptVersion: GALLERY_PROMPT_VERSION,
            generatedAt: now(),
        });
        // 描述/标签变了，缓存里的文本向量对应的旧描述已经过期：顺手清掉（下次索引
        // 会按新文本重算；不清也不会被误用 —— 命中校验比 textHash，但白占内存）。
        dropCachedVectors(item.id);
        return {
            ok: true,
            item: stored.item,
            aesthetic: stored.item.aesthetic,
            note: [
                viaThumb ? '原图是 ' + originalMedia + '，这次改用 JPEG 缩略图送视觉模型。' : '',
                result.modalitiesKnown === false
                    ? '模型没有声明是否支持图片输入（inputModalities 缺失），这次调用成功了，但能力未经声明确认。'
                    : '',
            ].filter((line) => line !== '').join(' '),
        };
    }

    async function status() {
        await loadState();
        const items = Object.values(state.items);
        const probe = await readProbe();
        const ready = imageEmbeddingReady(config.imageEmbedding);
        const vision = visionReady(config.vision);
        const withThumb = items.filter((item) => item.thumb !== null).length;
        const withAesthetic = items.filter((item) => item.aesthetic !== null).length;
        const withFolder = items.filter((item) => folderOf(item) !== '').length;
        const folders = folderRows();
        return {
            ok: true,
            root,
            version: GALLERY_VERSION,
            counts: { items: items.length, withThumb, withAesthetic, withFolder, folders: folders.length },
            folders,
            thumbnail: { configured: typeof thumbnailer === 'function', lastError: lastThumbError },
            lexical: { available: true, note: '中文按二元组切词 + IDF；不依赖外部服务。' },
            textEmbedding: {
                kind: 'text',
                mode: config.textEmbedding.mode,
                remote: canUseRemoteEmbedding(config.textEmbedding),
                model: canUseRemoteEmbedding(config.textEmbedding) ? config.textEmbedding.model : LOCAL_EMBEDDING_MODEL,
                dimensions: config.textEmbedding.dimensions || 0,
                note: canUseRemoteEmbedding(config.textEmbedding)
                    ? '描述、标签与查询词会发给远端文本 embedding（可能计费）；搜索/索引仍要显式 allowUpload:true，未确认时用本地哈希向量。文本 embedding 与图文多模态是两个能力。'
                    : '当前是本地哈希向量：只补字面召回，不是语义模型。',
            },
            imageEmbedding: {
                kind: 'multimodal',
                provider: config.imageEmbedding.provider,
                model: config.imageEmbedding.model,
                configured: ready.ok,
                probed: probe?.ok === true,
                dim: probe?.ok === true ? probe.dim : 0,
                note: !ready.ok
                    ? ready.error
                    : (probe?.ok === true
                        ? '图文对齐已通过探针；文字搜图 / 以图搜图可用，但发查询文本或图片前仍需显式 allowUpload:true（可能计费）。'
                        : '端点已配置但还没通过探针：图文信号会跳过，先跑 probe。'),
            },
            vision: {
                kind: 'vision',
                channel: config.vision.channel,
                provider: config.vision.provider,
                model: config.vision.model,
                configured: vision.ok,
                note: vision.ok ? '描述仍要显式 allowUpload 才会把图片发出去（可能计费）。' : vision.error,
            },
            uploadPolicy: '默认不联网：describe / probe / 图片向量化 / 文字搜图 / 以图搜图 / 远端文本向量化都会把对应内容（图片，或查询词/描述/标签）发给远端，可能计费，均需显式 allowUpload:true；未确认时文本走本地哈希。远端文本 embedding 与图文多模态是两个独立能力。',
        };
    }

    async function search(params = {}) {
        await loadState();
        const cfg = params.config !== undefined && params.config !== null
            ? normalizeGalleryConfig(params.config)
            : config;
        const query = asText(params.query).trim();
        const imageId = asText(params.imageId ?? params.image).trim().toLowerCase();
        const allowUpload = params.allowUpload === true;
        const weights = { ...DEFAULT_WEIGHTS, ...(params.weights ?? {}) };
        const limit = Number.isFinite(params.limit) ? Math.min(200, Math.max(1, Math.trunc(params.limit))) : 30;
        const wantedOffset = Number.isFinite(params.offset) ? Math.max(0, Math.trunc(params.offset)) : 0;
        const all = Object.values(state.items);
        let candidates = all.filter((item) => matchesFilters(item, params));
        let queryImage = null;
        if (imageId !== '') {
            queryImage = state.items[imageId] ?? null;
            if (queryImage === null) {
                return { ok: false, code: 'not-found', error: '作为查询的那张图不在图库里。' };
            }
            candidates = candidates.filter((item) => item.id !== queryImage.id);
        }
        const signals = [];
        const reports = {};

        if (query !== '') {
            const scores = lexicalScores(candidates, query);
            signals.push({ name: 'lexical', weight: Number(weights.lexical) || 0, scores });
            reports.lexical = { used: true, note: '词法：中文二元组 + IDF 覆盖度。' };
        } else {
            reports.lexical = { used: false, reason: '没有查询词。' };
        }

        if (query !== '') {
            const scores = new Map(candidates.map((item) => [item.id, tagScoreOf(item, query)]));
            const nonZero = [...scores.values()].some((value) => value > 0);
            signals.push({ name: 'tag', weight: Number(weights.tag) || 0, scores });
            reports.tag = { used: true, matched: nonZero, note: nonZero ? '命中标签（精确 1.0 / 包含 0.6）。' : '没有标签命中。' };
        } else {
            reports.tag = { used: false, reason: '没有查询词。' };
        }

        // 两段式候选（第一百一十二轮）：词法与标签都是「语料内的」信号，先在内存里排一遍，
        // 把要读盘 / 可能要发请求的向量阶段收窄到前 K 张；1 万张图的图库以前每个向量
        // 信号都要读全量向量（实测 5.1 s），而排序真正需要的只是头部。
        // 词法与标签全零（纯语义查询 / 查询词全是生词）时不截断 —— 那种查询只能靠向量。
        let vectorCandidates = candidates;
        let vectorTruncated = false;
        const cheapSignals = signals.filter((signal) => signal.name === 'lexical' || signal.name === 'tag');
        const cheapWeight = cheapSignals.reduce((sum, signal) => sum + signal.weight, 0);
        if (cheapSignals.length > 0 && cheapWeight > 0 && candidates.length > 0) {
            const pre = candidates.map((item) => ({
                item,
                score: cheapSignals.reduce((sum, signal) => sum + (signal.scores.get(item.id) ?? 0) * signal.weight, 0) / cheapWeight,
            })).filter((entry) => entry.score > 0);
            const keep = Math.max(200, limit * 5);
            if (pre.length > keep) {
                pre.sort((left, right) => right.score - left.score
                    || asText(right.item.facts?.addedAt).localeCompare(asText(left.item.facts?.addedAt)));
                vectorCandidates = pre.slice(0, keep).map((entry) => entry.item);
                vectorTruncated = true;
            }
        }

        // 权重为 0 的信号不参与融合，也不该为它去算向量（远端模型还可能计费）。
        const textVectorWeight = Number(weights.textVector) || 0;
        if (query !== '' && cfg.textEmbedding.mode !== 'off' && vectorCandidates.length > 0 && textVectorWeight > 0) {
            const remoteText = canUseRemoteEmbedding(cfg.textEmbedding);
            const textAllowed = allowUpload === true;
            const textCfg = remoteText && !textAllowed ? { ...cfg.textEmbedding, mode: 'local' } : cfg.textEmbedding;
            const embedded = await embedTexts({ texts: [query], config: textCfg, fetchImpl });
            if (!embedded.ok) {
                reports.textVector = { used: false, reason: embedded.error };
            } else {
                const vector = embedded.vectors[0];
                const dim = vector?.length ?? 0;
                const model = embedded.model;
                const key = dim > 0 ? textVectorKey(model, dim) : '';
                const scores = new Map();
                let covered = 0;
                // 一次并发取回整批向量：逐个 await 会把「检索」拖成 N 次读盘。
                const cachedVectors = key === '' ? vectorCandidates.map(() => null) : await readVectors('text', key, vectorCandidates);
                for (let at = 0; at < vectorCandidates.length; at += 1) {
                    const item = vectorCandidates[at];
                    const cached = cachedVectors[at];
                    const textHash = documentHashOf(item);
                    if (cached !== null && cached.textHash === textHash && cached.vector?.length === dim) {
                        scores.set(item.id, Math.max(0, cosineSimilarity(vector, asVector(cached.vector))));
                        covered += 1;
                    } else {
                        scores.set(item.id, 0);
                    }
                }
                const usable = covered > 0;
                if (usable) signals.push({ name: 'textVector', weight: textVectorWeight, scores });
                reports.textVector = {
                    used: usable,
                    model,
                    dim,
                    mode: embedded.mode,
                    degraded: embedded.degraded === true,
                    covered,
                    total: vectorCandidates.length,
                    ...(vectorTruncated ? { prefilteredFrom: candidates.length } : {}),
                    note: !usable
                        ? (remoteText && !textAllowed
                            ? '远端文本向量需要显式 allowUpload:true；这次用本地哈希向量，本地还没有缓存（先索引）。'
                            : '没有与当前文本向量模型匹配的缓存向量：先运行向量化；这次没有把缺失项当成 0 分参与融合。')
                        : (embedded.degraded || embedded.mode === 'local'
                            ? (remoteText && !textAllowed
                                ? '远端文本向量需要显式 allowUpload:true；这次用本地哈希向量（未联网），只补字面召回。'
                                : '描述与标签的本地哈希向量：只补字面召回，不是语义模型。')
                            : '描述与标签的文本向量（语义能力取决于所配端点）。'),
                    ...(embedded.error ? { error: embedded.error } : {}),
                    ...(remoteText && !textAllowed ? { remoteBlocked: true } : {}),
                };
            }
        } else {
            reports.textVector = { used: false, reason: cfg.textEmbedding.mode === 'off'
                ? '文本向量在设置里关掉了。'
                : textVectorWeight <= 0
                    ? '文本向量权重为 0（配置里被关掉或权重传了 0），这次不算这条信号。'
                    : '没有查询词或没有候选。' };
        }

        let probe = null;
        const imageTextWeight = Number(weights.imageText) || 0;
        if (query !== '' && vectorCandidates.length > 0 && imageTextWeight > 0) {
            const ready = imageEmbeddingReady(cfg.imageEmbedding);
            probe = ready.ok ? await readProbe() : null;
            if (!ready.ok) {
                reports.imageText = { used: false, reason: ready.error + ' 没有拿文本向量去比图片向量。' };
            } else if (allowUpload !== true) {
                // 默认零请求：配置了多模态端点不等于同意把查询词发出去。
                // 只有调用方显式 allowUpload:true 才走 imageText。
                reports.imageText = {
                    used: false,
                    reason: '文字查询的多模态向量会把查询词发给图文端点（可能计费）。确认后传 allowUpload:true；这次没有发请求。',
                };
            } else if (probe === null || probe.ok !== true) {
                reports.imageText = { used: false, reason: '多模态端点还没通过探针（文本与图片同维），图文对齐信号跳过。' };
            } else {
                const embedder = createImageEmbedder(cfg.imageEmbedding, { fetchImpl, env });
                const result = await embedder.embedTexts([query], { inputType: 'query' });
                if (!result.ok) {
                    reports.imageText = { used: false, reason: '查询文本的多模态向量失败：' + result.error };
                } else if (result.dim !== probe.dim) {
                    reports.imageText = { used: false, reason: '查询文本向量 ' + result.dim + ' 维与图片空间 ' + probe.dim + ' 维不一致，已跳过。' };
                } else {
                    const key = imageVectorKey(cfg.imageEmbedding, probe.dim);
                    const scores = new Map();
                    let covered = 0;
                    const cachedVectors = await readVectors('image', key, vectorCandidates);
                    for (let at = 0; at < vectorCandidates.length; at += 1) {
                        const item = vectorCandidates[at];
                        const cached = cachedVectors[at];
                        if (cached !== null && cached.dim === probe.dim && cached.vector?.length === probe.dim) {
                            scores.set(item.id, Math.max(0, cosineSimilarity(result.vectors[0], asVector(cached.vector))));
                            covered += 1;
                        } else {
                            scores.set(item.id, 0);
                        }
                    }
                    if (covered > 0) {
                        signals.push({ name: 'imageText', weight: imageTextWeight, scores });
                    }
                    reports.imageText = {
                        used: covered > 0,
                        provider: cfg.imageEmbedding.provider,
                        model: cfg.imageEmbedding.model,
                        dim: probe.dim,
                        covered,
                        total: vectorCandidates.length,
                        ...(vectorTruncated ? { prefilteredFrom: candidates.length } : {}),
                        note: covered > 0
                            ? '文字查询与图片向量在同一多模态空间里比较。'
                            : '还没有图片向量：先向量化（需要显式 allowUpload）。',
                    };
                }
            }
        } else {
            reports.imageText = { used: false, reason: imageTextWeight <= 0
                ? '图文对齐权重为 0，这次不算这条信号（也不会把查询词发给图文端点）。'
                : '没有查询词或没有候选。' };
        }

        // imageImage 是独立信号；老配置只写 imageText 权重时沿用旧值，
        // 避免升级后以图搜图的排序突然换一套权重。
        const imageImageWeight = params.weights?.imageImage !== undefined
            ? Number(params.weights.imageImage) || 0
            : params.weights?.imageText !== undefined
                ? Number(params.weights.imageText) || 0
                : DEFAULT_WEIGHTS.imageImage;
        if (queryImage !== null && imageImageWeight > 0) {
            const ready = imageEmbeddingReady(cfg.imageEmbedding);
            probe = probe ?? (ready.ok ? await readProbe() : null);
            if (!ready.ok) {
                reports.imageImage = { used: false, reason: ready.error + ' 以图搜图不可用；没有拿文本向量代替。' };
            } else if (probe === null || probe.ok !== true) {
                reports.imageImage = { used: false, reason: '多模态端点还没通过探针，以图搜图信号跳过。' };
            } else if (allowUpload !== true) {
                reports.imageImage = { used: false, reason: '以图搜图会把查询图发给多模态端点（可能计费）。确认后传 allowUpload:true。' };
            } else if (vectorCandidates.length === 0) {
                reports.imageImage = { used: false, reason: '图库里还没有其它候选图（查询图本身不计入结果）。' };
            } else {
                const embedder = createImageEmbedder(cfg.imageEmbedding, { fetchImpl, env });
                const queryInput = await embeddingImageInput(queryImage, cfg.imageEmbedding);
                if (!queryInput.ok) {
                    reports.imageImage = { used: false, reason: queryInput.error };
                } else {
                    const result = await embedder.embedImages([queryInput.image], { inputType: 'query' });
                    if (!result.ok) {
                        reports.imageImage = { used: false, reason: '查询图的向量失败：' + result.error };
                    } else if (result.dim !== probe.dim) {
                        reports.imageImage = { used: false, reason: '查询图向量 ' + result.dim + ' 维与图片空间 ' + probe.dim + ' 维不一致，已跳过。' };
                    } else {
                        const key = imageVectorKey(cfg.imageEmbedding, probe.dim);
                        const scores = new Map();
                        let covered = 0;
                        const cachedVectors = await readVectors('image', key, vectorCandidates);
                        for (let at = 0; at < vectorCandidates.length; at += 1) {
                            const item = vectorCandidates[at];
                            const cached = cachedVectors[at];
                            if (cached !== null && cached.dim === probe.dim && cached.vector?.length === probe.dim) {
                                scores.set(item.id, Math.max(0, cosineSimilarity(result.vectors[0], asVector(cached.vector))));
                                covered += 1;
                            } else {
                                scores.set(item.id, 0);
                            }
                        }
                        if (covered > 0) signals.push({ name: 'imageImage', weight: imageImageWeight, scores });
                        reports.imageImage = {
                            used: covered > 0,
                            dim: probe.dim,
                            covered,
                            total: vectorCandidates.length,
                            ...(vectorTruncated ? { prefilteredFrom: candidates.length } : {}),
                            note: covered > 0 ? '以图搜图：查询图与候选图在同一多模态空间里比较。' : '还没有候选图片向量。',
                        };
                    }
                }
            }
        } else {
            reports.imageImage = { used: false, reason: queryImage !== null && imageImageWeight <= 0
                ? '以图搜图权重为 0，这次不算这条信号（也不会把查询图发给图文端点）。'
                : '没有提供图库内的查询图。' };
        }

        const active = signals.filter((signal) => signal.weight > 0);
        const denominator = active.reduce((sum, signal) => sum + signal.weight, 0) || 1;
        // 分项分数（parts）只为最终返回的那几条算：1 万张图时对全量候选逐条拼对象
        // 纯属浪费，而 parts 本来就只出现在结果里。
        const scored = candidates.map((item) => {
            let sum = 0;
            for (const signal of active) sum += (signal.scores.get(item.id) ?? 0) * signal.weight;
            return { item, score: sum / denominator };
        });
        scored.sort((left, right) => right.score - left.score
            || asText(right.item.facts?.addedAt).localeCompare(asText(left.item.facts?.addedAt)));
        const queryActive = query !== '' || queryImage !== null;
        // 有查询词（或查询图）时只保留真正有信号的候选。零分条目是「没命中」，
        // 不是「相似度为 0 的命中」：把它们一起返回会让客户端永远进不了空态，
        // 看起来像「搜什么都能搜到整库」。只有硬过滤（标签/分类/收藏）没有查询
        // 条件时才完整返回过滤结果。
        // 零分与负分都不是「命中」：负的图文余弦表示不相似，留着它会让一次
        // 无结果的检索看起来仍然搜到了东西。只保留正分候选；只有硬过滤
        // （标签 / 分类 / 收藏）没有查询条件时才完整返回过滤结果。
        const matched = queryActive ? scored.filter((entry) => entry.score > 0) : scored;
        // 空库 / 筛选后无候选 / 有候选但零命中，这三种空结果的可操作下一步完全不同：
        // 把库内总量与候选数一起回给调用方，工具和面板才不用猜（第一百二十三轮）。
        const library = {
            total: all.length,
            candidates: candidates.length,
            filteredOut: all.length - candidates.length,
            queryActive,
            matched: matched.length,
        };
        const reason = matched.length > 0
            ? ''
            : all.length === 0
                ? 'empty-library'
                : candidates.length === 0
                    ? 'no-candidates'
                    : queryActive
                        ? 'no-match'
                        : '';
        const maxOffset = matched.length === 0 ? 0 : Math.floor((matched.length - 1) / limit) * limit;
        const offset = Math.min(wantedOffset, maxOffset);
        return {
            ok: true,
            query,
            imageId: queryImage?.id ?? '',
            total: matched.length,
            offset,
            limit,
            reason,
            library,
            signals: reports,
            activeSignals: active.map((signal) => signal.name),
            items: matched.slice(offset, offset + limit).map((entry) => {
                const parts = {};
                if (queryActive) {
                    for (const signal of active) {
                        parts[signal.name] = Number((signal.scores.get(entry.item.id) ?? 0).toFixed(4));
                    }
                }
                return summarize(entry.item, {
                    score: Number(entry.score.toFixed(4)),
                    parts,
                    ...(queryActive ? {} : { score: null }),
                });
            }),
            notes: buildSearchNotes({ reports, signals, queryActive, matched: matched.length, library }),
        };
    }

    function buildSearchNotes({ reports, signals, queryActive, matched = 0, library = null }) {
        const notes = [];
        const total = Number(library?.total ?? 0);
        const candidates = Number(library?.candidates ?? 0);
        if (total === 0) {
            return ['图库是空的（0 张）：先用 add 从工作目录导入图片，再搜。'];
        }
        if (!queryActive) {
            // 没有查询词但硬过滤把候选排空时，仍要说清是「筛选没图」而不是「图库没图」。
            if (matched === 0 && candidates === 0) {
                return ['当前筛选下没有候选图片：图库共 ' + total + ' 张，全被标签 / 分类 / 收藏 / 文件夹条件排除了。清掉筛选再搜。'];
            }
            return ['没有查询词也没有查询图：按入库时间列最近图片。'];
        }
        if (matched === 0) {
            if (candidates === 0) {
                notes.push('当前筛选下没有候选图片：图库共 ' + total + ' 张，全被标签 / 分类 / 收藏 / 文件夹条件排除了。清掉筛选再搜。');
            } else {
                notes.push('扫了 ' + candidates + ' 张候选，没有一张命中：换个词，或先确认已建文本向量 / 图文向量。');
            }
        }
        if (signals.length === 0) notes.push('没有可用的检索信号。');
        if (reports.textVector?.used === false && reports.textVector?.reason !== undefined) notes.push('文本向量：' + reports.textVector.reason);
        if (reports.textVector?.remoteBlocked === true && reports.textVector?.note) notes.push('文本向量：' + reports.textVector.note);
        if (reports.imageText?.used === false && reports.imageText?.reason !== undefined) notes.push('图文对齐：' + reports.imageText.reason);
        if (reports.imageImage?.used === false && reports.imageImage?.reason !== undefined) notes.push('以图搜图：' + reports.imageImage.reason);
        notes.push('分数是各信号加权后的可解释融合；不是概率，也不代表语义能力已经可用。');
        return notes;
    }

    /**
     * 把库里已有的 AVIF 批量转成 JPEG（第一百二十五轮）。
     *
     * 新入库的 AVIF 已经在 addBytes 里转过了；这个入口是给升级前入库的老图用的。
     * 转换在 manifest 锁外做（ffmpeg 每张几十到几百毫秒，58 张不能占着跨进程锁），
     * 全部成功或部分成功后再拿锁一次性改 manifest，失败的单张保留 AVIF 并回原因。
     */
    async function convertAvifItems(options = {}) {
        if (typeof jpegConverter !== 'function') {
            return { ok: false, code: 'no-converter', error: '没有可用的 JPEG 转换器（需要 ffmpeg）。AVIF 原样保留。', converted: 0, failed: [] };
        }
        const wanted = Array.isArray(options.ids) && options.ids.length > 0
            ? new Set(options.ids.map((id) => asText(id).trim().toLowerCase()))
            : null;
        await loadState();
        const candidates = Object.values(state.items).filter((item) => {
            const isAvif = item.facts?.ext === 'avif' || item.facts?.mediaType === 'image/avif';
            return isAvif && (wanted === null || wanted.has(item.id));
        });
        if (candidates.length === 0) return { ok: true, converted: 0, scanned: 0, failed: [] };
        const converted = [];
        const failed = [];
        for (const item of candidates) {
            const suffix = process.pid + '-' + randomUUID();
            const sourcePath = join(root, '.convert-source-' + item.id + '-' + suffix + '.avif');
            const targetPath = join(root, '.convert-target-' + item.id + '-' + suffix + '.jpg');
            try {
                const bytes = await readFile(join(root, item.original));
                await writeFile(sourcePath, bytes);
                const out = await jpegConverter({ sourcePath, targetPath });
                if (out?.ok !== true) {
                    failed.push({ id: item.id, error: out?.reason ?? '转换器没有返回成功。' });
                    continue;
                }
                const data = await readFile(targetPath);
                const sniff = sniffImageBytes(data);
                if (sniff === undefined || sniff.mime !== 'image/jpeg') {
                    failed.push({ id: item.id, error: '转换产物不是 JPEG，已保留原图。' });
                    continue;
                }
                let thumbReady = false;
                if (typeof thumbnailer === 'function') {
                    const thumbTmp = join(paths.thumbs, item.id + '.jpg.tmp-' + suffix);
                    try {
                        const made = await makeThumb(targetPath, thumbTmp);
                        if (made.ok === true) {
                            await renameWithRetry(thumbTmp, join(paths.thumbs, item.id + '.jpg'));
                            thumbReady = true;
                        }
                    } catch {
                        // 缩略图失败不影响原图转换；下次生成时还能补。
                    } finally {
                        try { await unlink(thumbTmp); } catch { /* 已改名或没写出 */ }
                    }
                }
                converted.push({ id: item.id, data, sniff, thumbReady });
            } catch (error) {
                failed.push({ id: item.id, error: error?.message ?? String(error) });
            } finally {
                try { await unlink(sourcePath); } catch { /* 已清理 */ }
                try { await unlink(targetPath); } catch { /* 已清理 */ }
            }
        }
        if (converted.length === 0) {
            return { ok: false, code: 'convert-failed', error: failed[0]?.error ?? '没有一张转换成功。', converted: 0, scanned: candidates.length, failed };
        }
        return await withWriteLock(async () => {
            await loadState(true);
            let done = 0;
            for (const entry of converted) {
                const current = state.items[entry.id];
                if (current === undefined) continue;
                const oldOriginal = current.original;
                const nextOriginal = 'originals/' + entry.id + '.jpeg';
                await writeAtomic(join(root, nextOriginal), entry.data);
                current.original = nextOriginal;
                current.facts = {
                    ...current.facts,
                    bytes: entry.data.length,
                    mediaType: 'image/jpeg',
                    ext: 'jpeg',
                    width: Number.isFinite(entry.sniff.width) ? entry.sniff.width : current.facts?.width ?? null,
                    height: Number.isFinite(entry.sniff.height) ? entry.sniff.height : current.facts?.height ?? null,
                    convertedFrom: current.facts?.convertedFrom ?? 'image/avif',
                };
                if (entry.thumbReady) current.thumb = 'thumbs/' + entry.id + '.jpg';
                current.updatedAt = now();
                if (typeof oldOriginal === 'string' && oldOriginal !== '' && oldOriginal !== nextOriginal) {
                    try { await unlink(join(root, oldOriginal)); } catch { /* 原文件可能已经不在 */ }
                }
                done += 1;
            }
            if (done > 0) await saveState();
            return {
                ok: true,
                converted: done,
                scanned: candidates.length,
                failed,
                note: failed.length === 0
                    ? '已把 ' + done + ' 张 AVIF 转成 JPEG（原图替换，条目 id 不变）。'
                    : '转换 ' + done + ' 张；' + failed.length + ' 张失败并保留 AVIF：' + failed[0].error,
            };
        });
    }

    return {
        root,
        paths,
        getConfig: () => config,
        configure(raw) {
            config = normalizeGalleryConfig(raw ?? {});
            return config;
        },
        addFromPath,
        addBytes,
        get,
        list,
        listFolders,
        createFolder,
        renameFolder,
        removeFolder,
        updateManual,
        setAesthetic,
        remove,
        convertAvifItems,
        describeImage: describeItem,
        ensureVectors,
        probeImage,
        status,
        search,
        documentTextOf,
        summarize,
    };
}
