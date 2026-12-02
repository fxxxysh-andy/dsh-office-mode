/**
 * 联网检索与取正文 —— office 自己的那条通道，第二十轮起是**多条**。
 *
 * ## 为什么要有这个模块
 *
 * 「办公模式」曾经是一份**没有** @deepseek-ai/dsh-tool-web 的组合（preset 的
 * plugins 列表就是那个会话的全部插件行），办公会话的工具面里因此没有
 * web_search / advanced_search / platform_search / web_fetch：
 * office_search_dispatch 把渠道派给子代理时会用工具白名单圈那几个名字，
 * 子代理一启动就报
 *   tools.restrict() names unknown global tools "web_search", …
 * 整条检索链 0/N 全部失败（2026-09-25 的真实会话 session6 就是这样）。
 *
 * 第二十九轮起办公 preset 曾声明 tool-web（第三十轮起又收掉了）；本模块**继续存在**，
 * 因为「按渠道覆盖检索、材料落盘再读」和「一个模型工具一把梭」是两件事：
 *
 *   - web_search / web_fetch 适合查一个事实点、打开一个页面
 *     （第三十轮新增的两个插件工具，走的正是本模块的免 Key 抓取通道）；
 *   - office_search_dispatch 负责渠道覆盖与取证落盘（topic / queries / paths 三种用法），
 *     而且在没有子代理工具的部署（别的 product、精简组合）里仍然要能单独跑通。
 *
 * 另外 web_search 的检索由宿主定策略，本模块的多通道能按机器情况换出口（含代理），
 * 两者互为备份 —— 一条路被挡时不至于整件事做不下去。
 *
 * ## 三层结构（第二十轮起，第三十轮调整主次）
 *
 *   1. **多路通道（src/web-providers.js）**：接缝（宿主 ctx.web）、
 *      DeepSeek Search API（直连）、OpenAI 兼容、DuckDuckGo（免 Key 抓取）、
 *      自建 SearXNG、Tavily、Brave、博查、Exa、Serper。每条通道自己发 HTTP、
 *      自己解析，返回统一形状。**默认顺序（第六十五轮）是 deepseek-api → seam →
 *      duckduckgo → searxng**：先走直连 Search API（快、不跑辅助模型），宿主
 *      接缝做第二手，免 Key 抓取做第三手。三方检索 API（tavily / bocha / serper …）
 *      不进默认顺序，只有显式点名（provider 参数或设置页固定）才用。
 *      `search.provider` 指定一条就只用那一条。
 *   2. **取正文**：自带的安全抓取优先（公网地址校验、只跟同源跳转、限长限时、
 *      PDF 交给 office.pdf 抽文本），宿主接缝兜底；两者拿到的页面都要过
 *      **成败哨兵**与**脚本式预处理**（见下）。
 *
 * 三层都不可用时给出可执行的说明（缺哪个 Key、怎么配），而不是沉默失败。
 *
 * ## 成败怎么判（第十八轮补：P0-8 / P0-9）
 *
 * 状态码**不足以**判断一次取正文成没成：区域封锁页、Cloudflare 拦截页与登录墙
 * 常常连状态码都是 200。本机实测：直连一个被墙站点的文档页拿到 **HTTP 200**，
 * 内容却是 447 KB 的「本区域不可用」—— 只看 `response.ok` 就会把封锁页当正文喂给模型，
 * 那比直接报错更糟，因为它看起来是成功的。所以每次取正文都过一遍
 * `inspectFetchedPage`（状态码 → 最终地址 → 正文特征 → 长度）。
 *
 * 抛出的 `WebAccessError.code` 经 `webFailureKind` 归到四类之一，反馈里按分类计数：
 * **配置缺失 / 网络出口不可达 / 目标站拒绝 / 没拿到结果**。四类的修法完全不同，
 * 压成一句「查不到」会让模型把「被墙」读成「环境不提供这项能力」（session6 就这么
 * 写进过长期记忆）。`test/web.mjs` 有一条漂移守卫：新加错误码必须登记分类。
 *
 * ## 失败状态按层记（第七十八轮补：S-07）
 *
 * 一张以 provider id 为键、检索与取正文共用的失败表，会把**一个页面的错误**升级成
 * **整条通道的错误**：某个 URL 被目标站拒绝 → 记接缝失败 → 同批其它 URL 不再走接缝
 * 兜底，后续检索也跳过它。现在状态分三份：检索通道健康（只记配置 / 认证 / 确定的
 * 连接级失败）、取正文通道健康（只有接缝**调用本身**没走通才记）、页面级失败
 * （按 URL 记，只影响这个 URL）。`empty` 这类查询级失败不升级成通道状态。
 *
 * ## 取回来的页面先清洗（第二十轮补）
 *
 * 取正文的出口从「`htmlToText` 一发了之」换成「哨兵判成败 → `preprocessPage`
 * 清洗 → 再进上下文」：
 *
 *   - 哨兵读**清洗前**的文本（清洗会把拦截页的样板一起删掉，用清洗后的文本判
 *     会把「目标站拒绝」误判成「正文几乎为空」）；
 *   - 返回给调用方的是**清洗后**的正文，附一份 `preprocess.stats`
 *     （去掉多少行、去重几行、留下多少字符），判错时看得见、也能退回 `off`。
 *
 * ## 出口代理与 PDF（第二十九轮补）
 *
 *   - **代理**：`search.proxy` 填了就装（见 src/web-proxy.js）。优先用宿主那份
 *     undici 建**插件私有**的分派器（只有本插件的联网走它，改设置当场生效）；
 *     拿不到 undici 才退回 Node 的 `http.setGlobalProxyFromEnv()`（进程级、
 *     只能装不能清）。本模块的 `defaultNetwork.fetch` 只负责把私有分派器挂到
 *     这一次请求上。
 *   - **PDF**：取正文撞上 `application/pdf` 时不再报「不支持的内容类型」——
 *     下载到临时文件后交给 office.pdf 的 `pdfText` 抽文本，正文进 `content`、
 *     页数与引擎进 `pdf`，并明确标注「没做网页预处理」。体积上限是**放弃线**
 *     （截断的 PDF 抽不出文本），抽不出文本（扫描件）按「没拿到结果」报。
 *
 * @module dsh-office-mode/web
 */
import { lookup as dnsLookup } from 'node:dns/promises';
import { mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { isIP } from 'node:net';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';

import { DEFAULT_FETCH_WEB } from './config.js';
import { pdfText } from './pdf.js';
import { activeDispatcher, shouldBypassProxy } from './web-proxy.js';
import {
    asText,
    describeWebFailure,
    messageOf,
    serviceOf,
    summarizeWebFailures,
    WebAccessError,
    webFailureKind,
    webFailureLabel,
    WEB_FAILURE_CODES,
    WEB_FAILURE_KINDS,
    withTimeout,
} from './web-errors.js';
import {
    PROVIDER_IDS,
    mapDeepSeekApiResponse,
    providerOf,
    probeProvider,
    resolveApiKey,
    resolveProviderOptions,
    resolveProviderOrder,
    searchProvider,
    settingsCellOf,
} from './web-providers.js';
import { preprocessPage, resolvePreprocessOptions } from './web-preprocess.js';

/** 接缝引擎：走宿主的 ctx.web。 */
export const WEB_ENGINE_SEAM = 'seam';
/** 自带引擎：本模块（或某条通道）自己发 HTTP。 */
export const WEB_ENGINE_BUILTIN = 'builtin';

// 错误层与通道层的公开面在这里**原样再导出**：外部（tools.js / search.js / 测试）
// 从第十六轮起就只认 `./web.js` 这一个入口，第二十轮拆模块不改变这个契约。
export {
    describeWebFailure,
    summarizeWebFailures,
    WebAccessError,
    webFailureKind,
    webFailureLabel,
    WEB_FAILURE_CODES,
    WEB_FAILURE_KINDS,
    PROVIDER_IDS,
    providerOf,
    settingsCellOf,
    probeProvider,
    resolveApiKey,
    resolveProviderOptions,
    resolveProviderOrder,
    searchProvider,
    resolvePreprocessOptions,
    mapDeepSeekApiResponse,
};
/**
 * 多条查询的结果按 URL 去重合并，整体截到 maxResults 条。
 *
 * 第十六轮就在这个位置：直查（office_search_dispatch）一条查询一次，多条查询的结果
 * 要合并成一份清单。与通道无关，所以留在编排层。
 */
export function mergeSources(results, maxResults) {
    const merged = [];
    const seen = new Set();
    for (const result of results ?? []) {
        for (const source of result?.sources ?? []) {
            const url = asText(source?.url);
            if (url === '' || seen.has(url)) continue;
            seen.add(url);
            merged.push({ ...source, url });
        }
    }
    if (Number.isFinite(maxResults) && merged.length > maxResults) {
        return { sources: merged.slice(0, maxResults), truncated: true };
    }
    return { sources: merged, truncated: false };
}

/**
 * 取宿主的 web 接缝（ctx.web）。
 *
 * 与 search.js 的 subagentsOf 同一条理由：cordis 的 ctx 代理读一个没写进
 * inject 的服务属性会**当场抛错**，所以一律经 ctx.get。接缝只是本插件的一项
 * 能力，缺了它其余能力照常，因此**不**写进模块级 inject。
 *
 * @param {object} [ctx] 插件上下文（cordis 的 ctx 或测试替身）
 * @returns {{search: Function, fetch: Function}|undefined}
 */
export function webSeamOf(ctx) {
    const service = serviceOf(ctx, 'web');
    if (service === undefined || service === null) return undefined;
    if (typeof service.search !== 'function' || typeof service.fetch !== 'function') return undefined;
    return service;
}

/**
 * 合并调用方给的选项与默认值。
 *
 * 接受的形状有**两种**，这是刻意的：
 *   - 直接传 `search.fetch` 那一份参数（取正文的上限，单测与老调用点这样用）；
 *   - 传整个 `search` 段（含 provider / providerOrder / providers / preprocess）。
 * 判据是「有没有那些新键」。返回对象是**取正文的一组扁平字段**（fetchTimeoutMs、
 * maxResults、fetchPages、maxBytes、maxChars、maxRedirects、pdfMaxBytes、
 * pdfMaxPages、userAgent），同时多出 `provider` / `providerOrder` / `providers` /
 * `preprocess` 四个编排字段。
 *
 * 第六十五轮之前这里叫 resolveBuiltinOptions，且还要从 `search.builtin` 里取
 * Key / 端点 / 模型 —— 那些是 Anthropic 通道的参数；通道删掉后这一层只剩
 * 「取正文」的刹车，参数名也因此改成 `search.fetch`。
 */
export function resolveWebOptions(raw) {
    const source = raw !== null && typeof raw === 'object' ? raw : {};
    const isSearchConfig = ['fetch', 'provider', 'providerOrder', 'providers', 'preprocess']
        .some((key) => Object.prototype.hasOwnProperty.call(source, key));
    const fetchRaw = isSearchConfig ? (source.fetch ?? {}) : source;
    const pick = (key, fallback) => (asText(fetchRaw[key]) !== '' ? asText(fetchRaw[key]) : fallback);
    const num = (key, fallback, min, max) => {
        const value = typeof fetchRaw[key] === 'number' ? fetchRaw[key] : Number.parseFloat(String(fetchRaw[key]));
        if (!Number.isFinite(value)) return fallback;
        return Math.min(max, Math.max(min, value));
    };
    const maxResultsDefault = DEFAULT_FETCH_WEB.maxResults;
    const providers = isSearchConfig && source.providers !== null && typeof source.providers === 'object' ? source.providers : {};
    return {
        fetchTimeoutMs: num('fetchTimeoutMs', DEFAULT_FETCH_WEB.fetchTimeoutMs, 5_000, 300_000),
        maxResults: num('maxResults', maxResultsDefault, 1, 20),
        fetchPages: num('fetchPages', DEFAULT_FETCH_WEB.fetchPages, 0, 5),
        maxBytes: num('maxBytes', DEFAULT_FETCH_WEB.maxBytes, 32_768, 32 * 1024 * 1024),
        maxChars: num('maxChars', DEFAULT_FETCH_WEB.maxChars, 1_000, 400_000),
        maxRedirects: num('maxRedirects', DEFAULT_FETCH_WEB.maxRedirects, 0, 10),
        pdfMaxBytes: num('pdfMaxBytes', DEFAULT_FETCH_WEB.pdfMaxBytes, 1024 * 1024, 128 * 1024 * 1024),
        pdfMaxPages: num('pdfMaxPages', DEFAULT_FETCH_WEB.pdfMaxPages, 1, 500),
        userAgent: pick('userAgent', DEFAULT_FETCH_WEB.userAgent),
        provider: isSearchConfig && asText(source.provider) !== '' ? asText(source.provider) : 'auto',
        providerOrder: isSearchConfig
            ? resolveProviderOrder('auto', source.providerOrder)
            : [...PROVIDER_IDS],
        providers,
        preprocess: resolvePreprocessOptions(isSearchConfig ? source.preprocess : undefined),
    };
}

/**
 * 某条通道这一次要用的参数：`search.providers.<id>` 是每条通道各自的家。
 *
 * 第六十五轮删掉 anthropic 的「老入口合流」之后，这里不再有特例 ——
 * 每条通道只读自己那一格，缺的键由 `resolveProviderOptions` 用默认值补齐。
 */
export function providerSourceOf(options, id) {
    const overrides = options?.providers?.[id];
    return overrides ?? {};
}

/** 一条通道在反馈里的中文名。 */
export function providerLabelOf(id) {
    return providerOf(id)?.label ?? id;
}

/** 引擎 + 通道 → 一句话（反馈与结果文件用）。 */
export function engineDescription(engine, provider) {
    if (engine === WEB_ENGINE_SEAM) return '宿主 web 服务（seam）';
    return providerLabelOf(provider ?? 'auto');
}

// ── 取正文：自带的 HTTP 实现 ────────────────────────────────────────────────

/** 允许抓取的协议与 URL 上限（与宿主 web-fetch-http 的策略同一口径）。 */
const MAX_URL_LENGTH = 2048;

/**
 * 把下载下来的 PDF 交给 office.pdf 抽文本（第二十九轮）。
 *
 * 为什么落在临时目录而不是缓存目录：PDF 只是「取正文」的中间物，抽完就删，
 * 缓存那套（键、淘汰、体积统计）对它没有价值，而临时目录天然是进程私有的。
 * 抽不出文本（扫描件）时把 pdfText 自己的提示带出去 —— 它会指向
 * office.pdf.pages() 渲染成图再看。
 */
export const defaultPdfReader = {
    async text(absolutePath, options) {
        // pdfText 只用到 env.resolve / env.root（后者给 displayPath 用）：路径本身是绝对的，
        // 原样返回即可；root 取文件所在目录，报错信息里就只出现文件名而不是整条临时路径。
        const env = { resolve: (path) => path, root: dirname(absolutePath) };
        const result = await pdfText(absolutePath, { from: 1, to: options.maxPages }, env);
        return { text: result.text, pages: result.pages, extractor: result.engine, hint: result.hint };
    },
};

/**
 * 只在测试里替换：DNS 解析、fetch 与 PDF 抽取。
 *
 * fetch 这两条路都从 `links` 出去：
 *   - 走进程级代理时，环境变量装的全局 dispatcher 自己生效，这里不必传东西；
 *   - 走私有分派器时（第二十九轮 `search.proxy`），把 agent 通过 `dispatcher`
 *     选项挂到这一次请求上 —— 只有本插件自己的联网受影响。
 */
const defaultNetwork = {
    lookup: dnsLookup,
    fetch: (url, init) => {
        // 本地地址（自建 SearXNG 默认端点在 127.0.0.1）一律不过代理：私有分派器不吃
        // NO_PROXY，这一步得自己做，才能与兜底那条路的行为一致。
        const dispatcher = shouldBypassProxy(url) ? undefined : activeDispatcher();
        return globalThis.fetch(url, dispatcher === undefined ? init : { ...init, dispatcher });
    },
    pdf: defaultPdfReader,
};

/**
 * 判断一个 IP 字面量是不是公网可路由地址。
 *
 * 这一段是自带的取正文唯一的 SSRF 防线：环回、私网、链路本地、CGNAT、
 * 组播、保留段与 IPv6 的 ULA/链路本地/NAT64 前缀都不许连。
 * 宿主接缝在的时候用不到它（那边的策略更严：解析后把地址钉死在连接上）。
 */
export function isPublicAddress(input) {
    const text = asText(input).replace(/^\[|\]$/g, '');
    const family = isIP(text);
    if (family === 4) {
        const parts = text.split('.').map((part) => Number.parseInt(part, 10));
        if (parts.length !== 4 || parts.some((part) => !Number.isInteger(part) || part < 0 || part > 255)) return false;
        const [a, b, c] = parts;
        if (a === 0 || a === 10 || a === 127) return false;
        if (a === 100 && b >= 64 && b <= 127) return false;
        if (a === 169 && b === 254) return false;
        if (a === 172 && b >= 16 && b <= 31) return false;
        if (a === 192 && b === 168) return false;
        if (a === 192 && b === 0 && c === 0) return false;
        if (a === 192 && b === 0 && c === 2) return false;
        if (a === 198 && (b === 18 || b === 19)) return false;
        if (a === 198 && b === 51 && c === 100) return false;
        if (a === 203 && b === 0 && c === 113) return false;
        if (a >= 224) return false;
        return true;
    }
    if (family === 6) {
        const groups = expandIpv6(text);
        if (groups === undefined) return false;
        const [g0, g1] = groups;
        const allZero = groups.every((group) => group === 0);
        if (allZero) return false;                                   // ::
        if (groups.slice(0, 7).every((group) => group === 0) && groups[7] === 1) return false; // ::1
        if ((g0 & 0xfe00) === 0xfc00) return false;                  // fc00::/7 ULA
        if ((g0 & 0xffc0) === 0xfe80) return false;                  // fe80::/10 链路本地
        if ((g0 & 0xff00) === 0xff00) return false;                  // ff00::/8 组播
        if (g0 === 0x2001 && g1 === 0x0db8) return false;            // 2001:db8::/32 文档用
        if (g0 === 0x0064 && g1 === 0xff9b) return false;            // 64:ff9b::/96 NAT64
        if (g0 === 0x2002) return false;                             // 2002::/16 6to4
        if (groups.slice(0, 5).every((group) => group === 0) && groups[5] === 0xffff) {
            // ::ffff:a.b.c.d —— 按内嵌的 IPv4 判。
            const embedded = [groups[6] >> 8, groups[6] & 0xff, groups[7] >> 8, groups[7] & 0xff].join('.');
            return isPublicAddress(embedded);
        }
        return true;
    }
    return false;
}

/** 把 IPv6 文本展开成 8 组 16 位整数；形状不认识时返回 undefined。 */
function expandIpv6(text) {
    const zoneFree = text.split('%')[0];
    const halves = zoneFree.split('::');
    if (halves.length > 2) return undefined;
    const parse = (part) => (part === '' ? [] : part.split(':').map((piece) => {
        if (piece.includes('.')) {
            const octets = piece.split('.').map((octet) => Number.parseInt(octet, 10));
            if (octets.length !== 4 || octets.some((octet) => !Number.isInteger(octet) || octet < 0 || octet > 255)) return undefined;
            return [(octets[0] << 8) | octets[1], (octets[2] << 8) | octets[3]];
        }
        if (!/^[0-9a-fA-F]{1,4}$/.test(piece)) return undefined;
        return [Number.parseInt(piece, 16)];
    }));
    const left = parse(halves[0]);
    const right = halves.length === 2 ? parse(halves[1]) : [];
    if (left === undefined || right === undefined) return undefined;
    const flatLeft = left.flat();
    const flatRight = right.flat();
    if (flatLeft.includes(undefined) || flatRight.includes(undefined)) return undefined;
    if (halves.length === 2) {
        const fill = 8 - flatLeft.length - flatRight.length;
        if (fill < 1) return undefined;
        return [...flatLeft, ...new Array(fill).fill(0), ...flatRight];
    }
    return flatLeft.length === 8 ? flatLeft : undefined;
}

/** 校验 URL：只许 http(s)、不许内嵌账号密码、长度受限。 */
export function validateUrl(input) {
    const text = asText(input);
    if (text.length > MAX_URL_LENGTH) throw new WebAccessError(`URL 超过 ${MAX_URL_LENGTH} 字符上限。`, 'OFFICE_WEB_INVALID_URL');
    let url;
    try {
        url = new URL(text);
    } catch (error) {
        throw new WebAccessError(`不是合法的 URL：${text}`, 'OFFICE_WEB_INVALID_URL', { cause: error });
    }
    if (url.protocol !== 'http:' && url.protocol !== 'https:') {
        throw new WebAccessError(`只支持 http / https，收到 ${url.protocol}`, 'OFFICE_WEB_INVALID_URL');
    }
    if (url.username !== '' || url.password !== '') {
        throw new WebAccessError('URL 里不允许带账号密码。', 'OFFICE_WEB_BLOCKED_URL');
    }
    return url;
}

/** 主机名必须解析到公网地址（IP 字面量直接判）。 */
async function assertPublicHost(hostname, network) {
    const bare = hostname.replace(/^\[|\]$/g, '');
    if (isIP(bare) !== 0) {
        if (!isPublicAddress(bare)) throw new WebAccessError(`主机 ${hostname} 不是公网地址，拒绝连接。`, 'OFFICE_WEB_BLOCKED_URL');
        return;
    }
    let addresses;
    try {
        addresses = await network.lookup(bare, { all: true, verbatim: true });
    } catch (error) {
        throw new WebAccessError(`解析不了主机 ${hostname}：${messageOf(error)}`, 'OFFICE_WEB_NETWORK');
    }
    if (!Array.isArray(addresses) || addresses.length === 0) {
        throw new WebAccessError(`主机 ${hostname} 没有解析到任何地址。`, 'OFFICE_WEB_NETWORK');
    }
    for (const entry of addresses) {
        if (!isPublicAddress(entry?.address)) {
            throw new WebAccessError(`主机 ${hostname} 解析到非公网地址（${entry?.address}），拒绝连接。`, 'OFFICE_WEB_BLOCKED_URL');
        }
    }
}

/** 把 Content-Type 归类成可读的正文类型；不支持的返回 undefined。 */
export function classifyContentType(contentType) {
    const mime = asText(contentType).replace(/;.*$/s, '').trim().toLowerCase();
    if (mime === 'text/html' || mime === 'application/xhtml+xml') return 'html';
    if (mime.startsWith('text/')) return 'text';
    if (mime === 'application/json' || mime === 'application/xml' || mime.endsWith('+json') || mime.endsWith('+xml')) return 'text';
    return undefined;
}

/** 从 Content-Type 里取 charset。 */
export function charsetOf(contentType) {
    return /;\s*charset\s*=\s*"?([^";]+)"?/i.exec(asText(contentType))?.[1]?.trim().toLowerCase();
}

/**
 * 这份响应是不是 PDF（第二十九轮）。
 *
 * Content-Type 说了算；它缺席或只有 `application/octet-stream` 这种含糊值时看 URL
 * 后缀 —— 学生题库、期刊与机构站点上这两种情况都常见。反过来，站点明确说了
 * text/html 就按 HTML 处理，不去猜后缀（有些下载页把 .pdf 挂在查询参数上）。
 */
export function looksLikePdf(contentType, url) {
    const mime = asText(contentType).replace(/;.*$/s, '').trim().toLowerCase();
    if (mime === 'application/pdf' || mime === 'application/x-pdf') return true;
    if (mime !== '' && mime !== 'application/octet-stream' && mime !== 'binary/octet-stream') return false;
    try {
        return new URL(String(url)).pathname.toLowerCase().endsWith('.pdf');
    } catch {
        return false;
    }
}

/** 按声明的编码解码；编码不认识时报错而不是给出乱码。 */
function decodeBytes(bytes, contentType) {
    const charset = charsetOf(contentType);
    try {
        return new TextDecoder(charset ?? 'utf-8').decode(bytes);
    } catch (error) {
        throw new WebAccessError(`响应声明的编码 ${charset} 不认识。`, 'OFFICE_WEB_UNSUPPORTED_TYPE', { cause: error });
    }
}

/** 读取响应体，最多 maxBytes 字节（超出即截断，不整包吞下）。 */
async function readCapped(response, maxBytes, signal) {
    if (response.body === null || response.body === undefined) return { bytes: new Uint8Array(0), truncated: false };
    const reader = response.body.getReader();
    const chunks = [];
    let total = 0;
    let truncated = false;
    for (;;) {
        if (signal?.aborted === true) {
            await reader.cancel().catch(() => {});
            throw new WebAccessError('取正文被取消。', 'OFFICE_WEB_ABORTED');
        }
        const { done, value } = await reader.read();
        if (done) break;
        const remaining = maxBytes - total;
        if (value.byteLength > remaining) {
            chunks.push(value.subarray(0, remaining));
            total += remaining;
            truncated = true;
            break;
        }
        chunks.push(value);
        total += value.byteLength;
    }
    await reader.cancel().catch(() => {});
    const bytes = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
        bytes.set(chunk, offset);
        offset += chunk.byteLength;
    }
    return { bytes, truncated };
}

/** 读响应体并套上取正文的错误分类（超时 / 取消 / 网络中断分得开）。 */
async function readBodyCapped(response, maxBytes, requestSignal, signal, options) {
    return readCapped(response, maxBytes, requestSignal).catch((error) => {
        if (error instanceof WebAccessError) throw error;
        // 读流中断：超时、调用方取消与网络断开在这里都会冒出来，按信号归类。
        const timedOut = signal?.aborted !== true && requestSignal?.aborted === true;
        throw new WebAccessError(
            timedOut ? `取正文超过 ${options.fetchTimeoutMs} 毫秒。` : `读取响应体失败：${messageOf(error)}`,
            timedOut ? 'OFFICE_WEB_TIMEOUT' : 'OFFICE_WEB_NETWORK',
            { cause: error },
        );
    });
}

/**
 * 取**字节**（不当作正文解码）—— 图片这类资源走它（历史遗留 `11-1`）。
 *
 * 为什么另开一条而不是扩 httpFetch：httpFetch 的产出是「可读正文」，一路上有
 * 内容类型白名单、哨兵、预处理与编码解码，全是文本语义；二进制走那条路只会
 * 在半途被判成「不支持的内容类型」。这里只做同一套**安全与限长**：地址校验
 * （SSRF 防线）、只跟同源跳转、按上限读、超时与取消分类 —— 复用同一批私有函数，
 * 所以策略只有一份实现。
 *
 * @param {string} input URL
 * @param {{maxBytes?: number, fetchTimeoutMs?: number, maxRedirects?: number, userAgent?: string, accept?: string}} [options]
 * @param {AbortSignal} [signal]
 * @returns {Promise<{url: string, statusCode: number, contentType: string, bytes: Uint8Array}>}
 */
export async function httpFetchBytes(input, options = {}, signal, network = defaultNetwork) {
    const url = validateUrl(input);
    const fetchTimeoutMs = Number(options.fetchTimeoutMs) > 0 ? Number(options.fetchTimeoutMs) : 30_000;
    const maxRedirects = Number.isFinite(Number(options.maxRedirects)) ? Math.max(0, Math.trunc(Number(options.maxRedirects))) : 3;
    const maxBytes = Number(options.maxBytes) > 0 ? Math.trunc(Number(options.maxBytes)) : 8 * 1024 * 1024;
    const requestSignal = withTimeout(signal, fetchTimeoutMs);
    let current = url;
    let hop = 0;
    for (;;) {
        await assertPublicHost(current.hostname, network);
        let response;
        try {
            response = await network.fetch(current.toString(), {
                method: 'GET',
                redirect: 'manual',
                headers: {
                    'user-agent': asText(options.userAgent) || 'dsh-office-mode',
                    accept: asText(options.accept) || 'image/*,*/*;q=0.8',
                },
                signal: requestSignal,
            });
        } catch (error) {
            if (signal?.aborted === true) throw new WebAccessError('取资源被取消。', 'OFFICE_WEB_ABORTED', { cause: error });
            throw new WebAccessError(`取资源失败：${messageOf(error)}`, 'OFFICE_WEB_NETWORK', { cause: error });
        }
        if (REDIRECT_STATUS.has(response.status)) {
            const location = response.headers.get('location');
            await response.body?.cancel?.().catch(() => {});
            if (location === null || location === undefined) {
                throw new WebAccessError(`HTTP ${response.status} 跳转但没有 Location 头。`, 'OFFICE_WEB_NETWORK');
            }
            if (hop >= maxRedirects) {
                throw new WebAccessError(`跳转超过 ${maxRedirects} 次上限。`, 'OFFICE_WEB_REDIRECT');
            }
            const next = validateUrl(new URL(location, current).toString());
            if (next.origin !== current.origin) {
                throw new WebAccessError(`跨站跳转到 ${next.origin} 不自动跟随，请直接用那个地址。`, 'OFFICE_WEB_REDIRECT');
            }
            current = next;
            hop += 1;
            continue;
        }
        if (response.status >= 400) {
            await response.body?.cancel?.().catch(() => {});
            throw new WebAccessError(`HTTP ${response.status}：${current.toString()}`, 'OFFICE_WEB_HTTP_ERROR');
        }
        const contentType = asText(response.headers.get('content-type')).replace(/;.*$/s, '').trim().toLowerCase();
        const { bytes, truncated } = await readBodyCapped(response, maxBytes, requestSignal, signal, { fetchTimeoutMs });
        if (truncated) {
            throw new WebAccessError(
                `这份资源超过 ${Math.round(maxBytes / 1024)} KB 上限（截断的图片没法用）：换一个小一点的尺寸，或先下载到本地。`,
                'OFFICE_WEB_UNSUPPORTED_TYPE',
            );
        }
        if (bytes.byteLength === 0) throw new WebAccessError(`响应体是空的：${current.toString()}`, 'OFFICE_WEB_EMPTY');
        return { url: current.toString(), statusCode: response.status, contentType, bytes };
    }
}

/**
 * 把下载下来的 PDF 写进临时文件，交给 office.pdf 抽文本（第二十九轮）。
 *
 * 无论成败都清掉临时文件。抽不出文本（扫描件 / 没有引擎）时抛 WebAccessError，
 * 分类分别是「没拿到结果」与「配置缺失」—— 两者的修法不同（换来源 vs 装引擎），
 * 压成一句会让人配错东西。
 */
async function pdfToText(bytes, options, requestSignal, reader, url) {
    if (bytes === undefined || bytes.byteLength === 0) {
        // 空响应体：不是引擎问题，也不是「抽不出文本」，而是这一页什么都没给。
        throw new WebAccessError(`响应体是空的，没有可抽文本的 PDF：${url}`, 'OFFICE_WEB_EMPTY');
    }
    // 魔数嗅探：Content-Type 说 PDF、后缀是 .pdf，内容却可能是一个 HTML 错误页。
    // 不先判这一下，它会被当成「抽不出来」报成「去装 pdftotext」—— 修法指错（审查 P2-5）。
    if (Buffer.from(bytes.subarray(0, 5)).toString('latin1') !== '%PDF-') {
        throw new WebAccessError(
            `这份响应标着 PDF（或链接以 .pdf 结尾），内容却不是 PDF（多半是一个 HTML 错误页）：${url}`,
            'OFFICE_WEB_UNSUPPORTED_TYPE',
        );
    }
    if (reader === undefined || reader === null || typeof reader.text !== 'function') {
        throw new WebAccessError(
            '这份来源是 PDF，但当前没有可用的抽取通道：装 poppler（pdftotext）或 Python 的 PyMuPDF 后重试，'
            + '或换一个 HTML 来源。',
            'OFFICE_WEB_PDF_ENGINE',
        );
    }
    const dir = join(tmpdir(), 'dsh-office-web');
    const file = join(dir, `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}.pdf`);
    try {
        mkdirSync(dir, { recursive: true });
        writeFileSync(file, bytes);
        if (requestSignal?.aborted === true) throw new WebAccessError('取正文被取消。', 'OFFICE_WEB_ABORTED');
        const extracted = await reader.text(file, {
            maxPages: options.pdfMaxPages,
            maxBytes: options.pdfMaxBytes,
            sourceUrl: url,
        });
        const text = asText(extracted?.text);
        if (text === '') {
            throw new WebAccessError(
                asText(extracted?.hint) || `PDF 里没有抽到文本（可能是扫描件）：${url}`,
                'OFFICE_WEB_EMPTY',
            );
        }
        return {
            text,
            pages: Number.isFinite(extracted?.pages) ? extracted.pages : 0,
            extractor: asText(extracted?.extractor),
            bytes: bytes.byteLength,
        };
    } catch (error) {
        if (error instanceof WebAccessError) throw error;
        throw new WebAccessError(
            `PDF 抽文本失败：${messageOf(error)}（缺抽取引擎时：装 poppler 的 pdftotext，或 Python 的 PyMuPDF）`,
            'OFFICE_WEB_PDF_ENGINE',
        );
    } finally {
        try {
            rmSync(file, { force: true });
        } catch {
            // 清不掉临时文件不影响这次取正文的结果。
        }
    }
}

// ── 内容级成败哨兵（P0-8）──────────────────────────────────────────────────

/**
 * 正文短到什么程度算「几乎为空」。
 *
 * 定得很低（20 字符）是**故意保守**：真正的拦截页、区域封锁页与 JS 空壳几乎都会
 * 落在这条线以下，而合法但简短的页面不该被误判 —— 误判的代价是丢掉一个真实来源，
 * 比漏判更贵。20–200 字符之间只给 `notice`，不判失败。
 */
const MIN_USEFUL_CHARS = 20;
/** 短于这个长度只提醒（不当失败）。 */
const SHORT_NOTICE_CHARS = 200;
/** 超过这个长度的正文不再做关键词扫描：避免长正文里一句巧合短语把真实来源判掉。 */
const SIGNATURE_SCAN_MAX = 4_000;

/** 命中即判「目标站拒绝」的正文特征。 */
const BLOCK_SIGNATURES = [
    { re: /attention required/i, what: 'Cloudflare 拦截页' },
    { re: /you have been blocked/i, what: 'Cloudflare 拦截页' },
    { re: /cf-error-details|cf_chl_/i, what: 'Cloudflare 拦截页' },
    { re: /just a moment\.\.\./i, what: 'Cloudflare 人机校验页' },
    { re: /enable javascript and cookies to continue/i, what: 'Cloudflare 人机校验页' },
    { re: /checking your browser before accessing/i, what: 'Cloudflare 人机校验页' },
    { re: /verify you are human/i, what: '人机校验页' },
    { re: /g-recaptcha|hcaptcha/i, what: '验证码页' },
    { re: /unavailable in your (region|country)/i, what: '区域封锁页' },
    { re: /not available in your (region|country)/i, what: '区域封锁页' },
    { re: /sign in to continue|please (sign|log) in to/i, what: '登录墙' },
    { re: /accounts\.google\.com\/o\/oauth2|consent\.google\.com/i, what: '登录/同意墙' },
];

/** 最终地址本身的特征 —— 比正文更可靠，区域封锁页常常连状态码都是 200。 */
const BLOCK_URL_SIGNATURES = [
    { re: /app-unavailable-in-region|unavailable-in-region/i, what: '区域封锁页' },
    { re: /challenge-platform|\/cdn-cgi\/challenge/i, what: '人机校验页' },
];

/**
 * 判定一次取正文的结果到底算不算成功 —— **不能只看状态码**。
 *
 * 2026-09-26 实测（这就是本函数存在的理由）：同一个 URL 在没走代理时返回
 * **HTTP 200**，内容却是 `claude.com/app-unavailable-in-region`（447 KB 的区域封锁页）。
 * 只看 `response.ok` 会把这页当成正文喂给模型 —— 比直接报错更糟，因为它看起来是成功的。
 *
 * 判定顺序按可靠性排：状态码 → 最终地址 → 正文特征 → 长度。
 * 传入的必须是**清洗前**的正文文本（见模块头「取回来的页面先清洗」）。
 *
 * @param {{statusCode?: number, url?: string, content?: string}} input
 * @returns {{ok: true, notice?: string}|{ok: false, code: string, reason: string}}
 */
export function inspectFetchedPage(input) {
    const statusCode = Number.isFinite(input?.statusCode) ? Number(input.statusCode) : 0;
    const url = asText(input?.url);
    const content = asText(input?.content);
    const length = content.length;

    // 1) 状态码最可靠。接缝可能回 0（未知），这时不判，交给后面几条。
    if (statusCode >= 400) {
        if (statusCode >= 500) {
            return { ok: false, code: 'OFFICE_WEB_NETWORK', reason: `目标站返回 HTTP ${statusCode}（服务端错误）。` };
        }
        const why = statusCode === 404 || statusCode === 410 ? '页面不存在' : '被挡或需要授权';
        return { ok: false, code: 'OFFICE_WEB_BLOCKED', reason: `目标站拒绝：HTTP ${statusCode}（${why}）。` };
    }

    // 2) 最终地址的特征。
    for (const { re, what } of BLOCK_URL_SIGNATURES) {
        if (re.test(url)) {
            return { ok: false, code: 'OFFICE_WEB_BLOCKED', reason: `抓到的不是原文，是${what}：${url}` };
        }
    }

    // 3) 正文特征：只在短文上扫。
    if (length <= SIGNATURE_SCAN_MAX) {
        for (const { re, what } of BLOCK_SIGNATURES) {
            if (re.test(content)) {
                return { ok: false, code: 'OFFICE_WEB_BLOCKED', reason: `抓到的不是原文，是${what}。` };
            }
        }
    }

    // 4) 几乎为空。
    if (length < MIN_USEFUL_CHARS) {
        return { ok: false, code: 'OFFICE_WEB_EMPTY', reason: `正文几乎为空（清洗后 ${length} 字符）。` };
    }

    if (length < SHORT_NOTICE_CHARS) {
        return { ok: true, notice: `正文偏短（${length} 字符），当来源用之前先打开核对。` };
    }
    return { ok: true };
}

const REDIRECT_STATUS = new Set([301, 302, 303, 307, 308]);

/** 预处理的结果接到取正文的返回值上：正文换成清洗后的那一份，报告一起带走。 */
function withPreprocess(input) {
    const result = preprocessPage(
        { html: input.kind === 'html' ? input.raw : '', text: input.content, url: input.url },
        input.options,
    );
    // 清洗后几乎为空时**退回清洗前**：哨兵已经判过成败，能到这里说明原文是正文；
    // 此时丢了内容比留着噪声更糟（例如页面本身就是一张清单）。
    const text = asText(result.text) === '' ? input.content : result.text;
    return {
        content: text,
        preprocess: {
            mode: result.mode,
            stats: { ...result.stats, outputChars: text.length },
            ...(result.meta.title === '' && result.meta.site === '' ? {} : { meta: result.meta }),
        },
    };
}

/**
 * 自带的取正文：校验地址 → GET → 只跟随同源跳转 → 限长解码 → 哨兵 → 清洗。
 *
 * 与宿主 web-fetch-http 的差别要照实说：那边解析一次 DNS 后把地址**钉**在连接上，
 * 本实现只做「连接前校验解析结果」，理论上挡不住 DNS 重绑定。所以接缝在的时候
 * 优先用接缝；这里是没有接缝时才走的兜底。
 */
export async function httpFetch(input, options, signal, network = defaultNetwork) {
    const url = validateUrl(input);
    const requestSignal = withTimeout(signal, options.fetchTimeoutMs);
    let current = url;
    let hop = 0;
    for (;;) {
        await assertPublicHost(current.hostname, network);
        let response;
        try {
            response = await network.fetch(current.toString(), {
                method: 'GET',
                redirect: 'manual',
                headers: {
                    'user-agent': options.userAgent,
                    accept: 'text/html,application/xhtml+xml,text/*;q=0.9,application/json;q=0.8',
                },
                signal: requestSignal,
            });
        } catch (error) {
            if (signal?.aborted === true) throw new WebAccessError('取正文被取消。', 'OFFICE_WEB_ABORTED', { cause: error });
            throw new WebAccessError(`取正文失败：${messageOf(error)}`, 'OFFICE_WEB_NETWORK', { cause: error });
        }
        if (REDIRECT_STATUS.has(response.status)) {
            const location = response.headers.get('location');
            await response.body?.cancel?.().catch(() => {});
            if (location === null || location === undefined) {
                throw new WebAccessError(`HTTP ${response.status} 跳转但没有 Location 头。`, 'OFFICE_WEB_NETWORK');
            }
            if (hop >= options.maxRedirects) {
                throw new WebAccessError(`跳转超过 ${options.maxRedirects} 次上限。`, 'OFFICE_WEB_REDIRECT');
            }
            const next = validateUrl(new URL(location, current).toString());
            if (next.origin !== current.origin) {
                throw new WebAccessError(`跨站跳转到 ${next.origin} 不自动跟随，请直接用那个地址。`, 'OFFICE_WEB_REDIRECT');
            }
            current = next;
            hop += 1;
            continue;
        }
        // 4xx/5xx 先判、先抛：不必把一个拦截页的正文读完（上限之内也是浪费），
        // 更不能把它当正文返回。200 的那些拦截页由后面的完整哨兵兜。
        if (response.status >= 400) {
            await response.body?.cancel?.().catch(() => {});
            const statusVerdict = inspectFetchedPage({ statusCode: response.status, url: current.toString(), content: '' });
            throw new WebAccessError(statusVerdict.reason, statusVerdict.code);
        }
        const contentType = response.headers.get('content-type');
        const kind = classifyContentType(contentType);
        const pdf = kind === undefined && looksLikePdf(contentType, current.toString());
        if (kind === undefined && !pdf) {
            await response.body?.cancel?.().catch(() => {});
            throw new WebAccessError(`不支持的内容类型：${asText(contentType) || '未知'}`, 'OFFICE_WEB_UNSUPPORTED_TYPE');
        }
        // PDF 走单独一条路：截断的 PDF 抽不出文本，所以体积上限是**放弃线**而不是截断线。
        if (pdf) {
            const { bytes, truncated } = await readBodyCapped(response, options.pdfMaxBytes, requestSignal, signal, options);
            if (truncated) {
                const limitMb = Math.round(options.pdfMaxBytes / 1024 / 1024);
                throw new WebAccessError(
                    `这份 PDF 超过 ${limitMb} MB 上限（截断的 PDF 抽不出文本）：换一个来源，或先下载到本地再用 office.pdf 读。`,
                    'OFFICE_WEB_PDF_TOO_BIG',
                );
            }
            const extracted = await pdfToText(bytes, options, requestSignal, network.pdf, current.toString());
            const clippedPdf = extracted.text.length > options.maxChars;
            // 短文本只提醒不判失败：PDF 的封面页、单题练习都很正常，但拿它当来源前该看一眼
            // （与 HTML 那条路的 SHORT_NOTICE_CHARS 同一取向，阈值相同）。
            const shortPdf = extracted.text.length < SHORT_NOTICE_CHARS
                ? `；文本很短（${extracted.text.length} 字符），当来源用之前先核对`
                : '';
            return {
                engine: WEB_ENGINE_BUILTIN,
                url: current.toString(),
                statusCode: response.status,
                kind: 'pdf',
                content: clippedPdf ? extracted.text.slice(0, options.maxChars) : extracted.text,
                pdf: {
                    pages: extracted.pages,
                    chars: extracted.text.length,
                    bytes: extracted.bytes,
                    extractor: extracted.extractor,
                },
                truncated: clippedPdf,
                notice: `这份来源是 PDF（${extracted.pages} 页${extracted.extractor === '' ? '' : '，抽取引擎 ' + extracted.extractor}）：`
                    + `正文由 office.pdf 抽文本，没做网页预处理${shortPdf}。`,
            };
        }
        const { bytes, truncated } = await readBodyCapped(response, options.maxBytes, requestSignal, signal, options);
        const decoded = decodeBytes(bytes, contentType);
        const clipped = decoded.length > options.maxChars;
        const raw = clipped ? decoded.slice(0, options.maxChars) : decoded;
        const content = kind === 'html' ? htmlToText(raw, options.maxChars) : raw;
        // 过哨兵：状态码、最终地址、正文特征、长度，任一命中就按失败抛出去，
        // 而不是把一个拦截页当作正文返回（P0-8）。判的是**清洗前**的文本。
        const verdict = inspectFetchedPage({ statusCode: response.status, url: current.toString(), content });
        if (verdict.ok !== true) throw new WebAccessError(verdict.reason, verdict.code);
        const processed = withPreprocess({ raw, content, kind, url: current.toString(), options: options.preprocess });
        return {
            engine: WEB_ENGINE_BUILTIN,
            url: current.toString(),
            statusCode: response.status,
            kind,
            content: processed.content,
            preprocess: processed.preprocess,
            truncated: truncated || clipped,
            ...(verdict.notice === undefined ? {} : { notice: verdict.notice }),
        };
    }
}

// ── HTML → 文本 ─────────────────────────────────────────────────────────────

const ENTITIES = {
    nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", ldquo: '“', rdquo: '”',
    mdash: '—', ndash: '–', hellip: '…', middot: '·', times: '×', copy: '©', reg: '®',
};

/** 解开常见实体（命名 + 十进制 + 十六进制）。 */
export function decodeEntities(text) {
    return String(text).replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (whole, body) => {
        if (body.startsWith('#x') || body.startsWith('#X')) {
            const code = Number.parseInt(body.slice(2), 16);
            return Number.isFinite(code) ? String.fromCodePoint(code) : whole;
        }
        if (body.startsWith('#')) {
            const code = Number.parseInt(body.slice(1), 10);
            return Number.isFinite(code) ? String.fromCodePoint(code) : whole;
        }
        const known = ENTITIES[body.toLowerCase()];
        return known ?? whole;
    });
}

/**
 * 把 HTML 收成可读文本。
 *
 * 不追求还原排版，只要求「读得出内容、链接留得下」：脚本/样式整段丢掉，
 * 块级标签换成换行，列表项加 `- `，标题加 `#`，链接写成 `[文字](地址)`，
 * 其余标签剥掉，实体解开，空行压缩。
 *
 * 第二十轮起它只用在**哨兵**与 **plain/off 模式**上：要进上下文的正文走
 * `web-preprocess.js` 那条管线（去样板 + 挑主容器 + 行级清洗）。
 *
 * @param {string} html 原始 HTML
 * @param {number} maxChars 结果上限
 */
export function htmlToText(html, maxChars = 20_000) {
    let text = String(html ?? '');
    text = text.replace(/<!--[\s\S]*?-->/g, '');
    text = text.replace(/<(script|style|noscript|template|svg|head)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, ' ');
    text = text.replace(/<a\b[^>]*href\s*=\s*("([^"]*)"|'([^']*)'|([^\s">]+))[^>]*>([\s\S]*?)<\/a\s*>/gi,
        (_whole, _attr, quoted, single, bare, inner) => {
            const label = String(inner).replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
            const href = quoted ?? single ?? bare ?? '';
            if (href === '' || href.startsWith('#') || href.startsWith('javascript:')) return label === '' ? ' ' : ' ' + label + ' ';
            return ` [${label === '' ? href : label}](${href}) `;
        });
    text = text.replace(/<h([1-6])\b[^>]*>/gi, (_whole, level) => '\n\n' + '#'.repeat(Number(level)) + ' ');
    text = text.replace(/<\/(h[1-6]|p|div|section|article|header|footer|main|blockquote|table|tr|ul|ol|dl|pre|figure)\s*>/gi, '\n');
    text = text.replace(/<br\s*\/?>/gi, '\n');
    text = text.replace(/<li\b[^>]*>/gi, '\n- ');
    text = text.replace(/<t[dh]\b[^>]*>/gi, ' | ');
    text = text.replace(/<[^>]*>/g, ' ');
    text = decodeEntities(text);
    text = text.replace(/\r\n?/g, '\n');
    text = text.split('\n').map((line) => line.replace(/[ \t\u00a0]+/g, ' ').trim()).join('\n');
    text = text.replace(/\n{3,}/g, '\n\n').trim();
    if (text.length > maxChars) text = text.slice(0, maxChars);
    return text;
}

/** 取网页标题。 */
export function htmlTitle(html) {
    const matched = /<title[^>]*>([\s\S]*?)<\/title\s*>/i.exec(String(html ?? ''));
    return matched === null ? '' : decodeEntities(matched[1]).replace(/\s+/g, ' ').trim();
}

// ── 统一入口 ────────────────────────────────────────────────────────────────

/**
 * 造一个联网访问器：按通道顺序检索，取正文接缝优先，失败原因按通道归并。
 *
 * 返回对象上的每个方法都把「用了哪条通道」带在结果里（`engine` + `provider`），
 * 反馈里就能照实写；所有通道都失败时抛 WebAccessError，消息里逐条给出原因
 * ——「没配 Key」「连不上」「被挡」三类修法不同，压成一句会让人配错东西。
 *
 * @param {object} [ctx] 插件上下文
 * @param {object} [rawOptions] `search` 段或 `search.fetch`（两种形状都认）
 * @param {object} [hooks] 测试注入点：{ web, fetch, lookup, home }
 */
export function createWebAccess(ctx, rawOptions, hooks = {}) {
    const options = resolveWebOptions(rawOptions);
    const network = {
        lookup: hooks.lookup ?? defaultNetwork.lookup,
        fetch: hooks.fetch ?? defaultNetwork.fetch,
        // PDF 抽取（第二十九轮）：单测可以塞一个假的，省掉真的起 pdftotext。
        pdf: hooks.pdf ?? defaultNetwork.pdf,
    };
    // hooks.web 给单测直接塞一个假接缝；没给才去 ctx 里取（undefined 表示「没有」）。
    const seam = 'web' in hooks ? hooks.web : webSeamOf(ctx);

    /**
     * 失败状态按「操作 + 通道 + 页面」分三份记（第七十八轮 S-07）。
     *
     * 旧版只有一张 `failed` 表、以 provider id 为键、检索与取正文共用：某个 URL 被
     * 目标站拒绝，`rememberFailure('seam')` 就把**整条通道**判死 —— 同批其它 URL
     * 不再走接缝兜底，后续检索也跳过它。那是把「一个页面的错误」升级成了「通道错误」。
     *
     * 现在：
     *   - `searchFailures`：检索通道健康。只记配置 / 认证 / 确定的连接级失败；
     *     `empty`（这次查询空手）与参数错误属于查询级，不升级成通道状态。
     *   - `fetchFailures`：取正文通道健康。只有接缝**这次调用本身没走通**才记
     *     （服务没就绪、传输层不通）；页面级的拒绝/空壳不算。
     *   - `pageFailures`：按 URL 记页面级失败，只影响这个 URL 的重试。
     *
     * 三份都连错误码一起记：只记 message 的话，后续命中缓存时只能重新包一个通用
     * 错误 —— 失败分类从「网络出口不可达」退化成「其它」（第三十三轮实测）。
     */
    const searchFailures = new Map();
    const fetchFailures = new Map();
    const pageFailures = new Map();
    /** 每条通道解析后的参数（同一通道重复检索不必重算）。 */
    const optionCache = new Map();

    function optionsOf(id) {
        if (!optionCache.has(id)) optionCache.set(id, resolveProviderOptions(id, providerSourceOf(options, id)));
        return optionCache.get(id);
    }

    /** 一条失败记录：原因与错误码一起留，别让后续调用把分类丢了。 */
    function failureRecordOf(error) {
        return {
            message: messageOf(error),
            code: typeof error?.code === 'string' && error.code !== '' ? error.code : 'OFFICE_WEB_ERROR',
        };
    }

    /** 记下一条通道的失败（检索与取正文各用各的表）。 */
    function rememberFailure(store, id, error) {
        const entry = failureRecordOf(error);
        store.set(id, entry);
        return entry;
    }

    /** 读回一条通道的失败记录（没有就当场建一条，调用点不必再判 undefined）。 */
    function failureEntryOf(store, id) {
        const entry = store.get(id);
        if (entry !== undefined) return entry;
        return { message: '这条通道还没试过。', code: 'OFFICE_WEB_ERROR' };
    }

    /** 页面级失败按 URL 缓存：同一个坏页面不反复打接缝，但不算通道坏了。 */
    function rememberPageFailure(url, error) {
        const key = asText(url);
        if (key === '') return;
        pageFailures.set(key, failureRecordOf(error));
    }

    /** 查询级失败：只说明「这次没搜到 / 参数不对 / 被取消」，不说明通道坏了。 */
    function queryLevelFailure(error) {
        const code = typeof error?.code === 'string' ? error.code : '';
        return webFailureKind(error) === 'empty'
            || code === 'OFFICE_WEB_INVALID_QUERY'
            || code === 'OFFICE_WEB_ABORTED';
    }

    /** 一次接缝检索。 */
    async function seamSearch(query, request, maxResults) {
        const result = await seam.search({ query, ...(maxResults === undefined ? {} : { maxResults }) }, request.signal);
        const sources = Array.isArray(result?.sources)
            ? result.sources.map((source) => ({ ...source, url: asText(source?.url) })).filter((source) => source.url !== '')
            : [];
        return {
            engine: WEB_ENGINE_SEAM,
            provider: 'seam',
            providerLabel: providerLabelOf('seam'),
            content: asText(result?.content),
            sources,
            truncated: result?.truncated === true,
        };
    }

    /**
     * 把接缝回来的响应体过哨兵与预处理；判定不过就抛。
     *
     * 抛出的错误是**页面级**的（拦截页 / 空壳 / 目标站拒绝），调用方只按 URL 记，
     * 不升级成接缝通道状态（S-07）。
     */
    function readSeamPage(result, url, preprocessOptions) {
        const body = result?.body ?? {};
        const content = asText(body.content);
        const finalUrl = asText(result?.url) || url;
        const statusCode = Number.isFinite(result?.statusCode) ? result.statusCode : 0;
        const kind = body.kind === 'html' ? 'html' : 'text';
        const text = kind === 'html' ? htmlToText(content, options.maxChars) : content.slice(0, options.maxChars);
        // 接缝也可能把拦截页当正文回来（它直接回响应体），所以这里同样过哨兵；
        // 判定失败就按失败处理 —— 不再把拦截页当正文返回。
        const verdict = inspectFetchedPage({ statusCode, url: finalUrl, content: text });
        if (verdict.ok !== true) throw new WebAccessError(verdict.reason, verdict.code);
        const processed = withPreprocess({ raw: content, content: text, kind, url: finalUrl, options: preprocessOptions });
        return {
            engine: WEB_ENGINE_SEAM,
            provider: 'seam',
            url: finalUrl,
            statusCode,
            kind,
            content: processed.content,
            preprocess: processed.preprocess,
            truncated: result?.truncated === true,
            ...(verdict.notice === undefined ? {} : { notice: verdict.notice }),
        };
    }

    /** 一次「自带通道」检索：先解析 Key，再交给对应适配器。 */
    async function channelSearch(id, query, request, maxResults) {
        const channelOptions = optionsOf(id);
        const apiKey = await resolveApiKey(ctx, channelOptions);
        const mapped = await searchProvider(id, {
            query,
            maxResults,
            options: channelOptions,
            fetchImpl: network.fetch,
            signal: request.signal,
            apiKey,
        });
        const sources = mapped.sources ?? [];
        const capped = Number.isFinite(maxResults) && sources.length > maxResults ? sources.slice(0, maxResults) : sources;
        return {
            engine: WEB_ENGINE_BUILTIN,
            provider: id,
            providerLabel: providerLabelOf(id),
            content: mapped.content ?? '',
            sources: capped,
            truncated: capped.length !== sources.length,
        };
    }

    /**
     * 每条通道现在能不能用（不联网，除了接缝那一条只看服务在不在）。
     * 设置页与失败提示都靠它说清「还差哪一步」。
     */
    const probeChannels = async () => {
        const list = [];
        for (const id of PROVIDER_IDS) {
            if (searchFailures.has(id)) {
                list.push({ id, label: providerLabelOf(id), ok: false, verified: false, reason: failureEntryOf(searchFailures, id).message });
                continue;
            }
            const verdict = await probeProvider(id, optionsOf(id), ctx, seam !== undefined);
            list.push({ id, label: providerLabelOf(id), ok: verdict.ok, verified: verdict.verified === true, reason: verdict.reason });
        }
        return list;
    };

    /** 当前可用的引擎与理由（不联网，设置页与反馈都用它）。 */
    const probe = async () => {
        const channels = await probeChannels();
        // 候选集合就是**这次真的会按顺序试的那些通道**：点名一条时只看那一条 ——
        // 否则「指名 deepseek-api 但没配 Key」会被别的免 Key 通道兜成「可用」，
        // 调用方以为配好了，实际每次检索都在报错。
        const order = options.provider === 'auto' ? options.providerOrder : [options.provider];
        const candidates = order.map((id) => channels.find((item) => item.id === id)).filter((item) => item !== undefined);
        const usable = candidates.filter((item) => item.ok);
        if (usable.length === 0) {
            return {
                ok: false,
                engine: null,
                provider: null,
                channels,
                reason: candidates.map((item) => item.label + '（' + item.reason + '）').join('；'),
            };
        }
        const first = usable[0];
        return {
            ok: true,
            engine: first.id === 'seam' ? WEB_ENGINE_SEAM : WEB_ENGINE_BUILTIN,
            provider: first.id,
            // verified 只对「真的问过运行时」的通道为真（接缝看服务在不在）；免 Key 抓取
            // 通道只看配置齐不齐 —— 出口通不通要等真发请求才知道，别把它说成「可用」。
            verified: first.verified === true,
            channels,
            reason: first.reason + (usable.length > 1 ? `；另有 ${usable.length - 1} 条已配置（可在设置页换）` : ''),
        };
    };

    /**
     * 把所有通道的失败原因压成一句可执行的话。
     *
     * `18-10` 的后半：P0-9 只做到「配置缺失」单独成类，这一版把**去设置页哪一格**
     * 算出来 —— 每条 config 类失败的通道各自给一行 `settingsCellOf(id)`，
     * 而不是让用户/模型在一组七八行里自己找。blocked 类仍是「换来源不重试」。
     */
    function failureSummary(errors) {
        const parts = errors.map((item) => `${item.label}：${describeWebFailure(item.error)}`);
        const configCells = [...new Set(errors
            .filter((item) => webFailureKind(item.error) === 'config')
            .map((item) => settingsCellOf(item.id))
            .filter((cell) => cell !== ''))];
        const advice = configCells.length > 0
            ? '缺 Key 或端点的通道按这里逐格配：' + configCells.join('；') + '。'
            : '';
        return `检索不到结果（${summarizeWebFailures(errors.map((item) => item.error))}）—— ${parts.join('；')}。${advice}`
            + '也可以直接用一条免 Key 的通道（duckduckgo / searxng），或在设置页「检索编排 → 联网通道」把 provider 固定成某一条。';
    }

    return {
        probe,
        /** 只看某条通道的可用性（设置页与单测用）。 */
        async probeChannel(id) {
            return probeProvider(id, optionsOf(id), ctx, seam !== undefined);
        },

        /**
         * 一次检索：按通道顺序试，第一条成功的就是结果。
         *
         * `request.provider` 给了就只走那一条（用户/模型明确点名的通道不该被
         * 悄悄换掉）；没给就按 `search.provider` / `providerOrder` 走。
         */
        async search(query, request = {}) {
            const text = asText(query);
            if (text === '') throw new WebAccessError('检索关键词不能为空。', 'OFFICE_WEB_INVALID_QUERY');
            const maxResults = Number.isFinite(request.maxResults) ? request.maxResults : options.maxResults;
            const explicit = asText(request.provider);
            let order;
            try {
                order = resolveProviderOrder(explicit !== '' ? explicit : options.provider, options.providerOrder);
            } catch (error) {
                throw error;
            }
            const errors = [];
            for (const id of order) {
                if (searchFailures.has(id)) {
                    const entry = failureEntryOf(searchFailures, id);
                    errors.push({ id, label: providerLabelOf(id), error: new WebAccessError(entry.message, entry.code) });
                    continue;
                }
                try {
                    const result = id === 'seam'
                        ? (seam === undefined
                            ? (() => { throw new WebAccessError('组合里没有 web 服务（ctx.web）。', 'OFFICE_WEB_PROVIDER'); })()
                            : await seamSearch(text, request, maxResults))
                        : await channelSearch(id, text, request, maxResults);
                    // 前面几条通道失败过才轮到这条：把失败名单带回去，调用方要照实说
                    // 「这是兜底」而不是「抓取通道通了」。
                    return errors.length === 0 ? result : { ...result, fallbackFrom: errors.map((item) => item.id) };
                } catch (error) {
                    // 查询级失败（这次空手 / 参数不对 / 被取消）不升级成通道状态：
                    // 同一条通道换一条查询仍可能出结果（S-07）。
                    if (!queryLevelFailure(error)) rememberFailure(searchFailures, id, error);
                    errors.push({ id, label: providerLabelOf(id), error });
                }
            }
            throw new WebAccessError(failureSummary(errors), errors[0]?.error?.code ?? 'OFFICE_WEB_ERROR', { cause: errors[0]?.error });
        },

        /**
         * 取一个 URL 的正文：自带抓取优先，失败退到宿主接缝（第三十轮起调换）。
         *
         * 为什么抓取优先：办公 preset 已不声明 tool-web，「网页抓取」是办公模式
         * 取正文的主路 —— 自带实现支持 PDF（office.pdf 抽文本）、有内容级哨兵
         * 与脚本式预处理，代理设置也直接管到它。宿主接缝（seam.fetch）降为兜底：
         * 自带抓取失败时再试它（两条路的出口本来就不同），失败原因都写进报错。
         *
         * `request.preprocess` 可以按次覆盖预处理模式（'article' / 'plain' / 'off'），
         * 用来给「这次要原始一点」的调用留出口。
         */
        async fetch(url, request = {}) {
            const preprocessOptions = request.preprocess === undefined
                ? options.preprocess
                : resolvePreprocessOptions({ ...options.preprocess, mode: request.preprocess });
            const errors = [];
            let lastError;
            try {
                return await httpFetch(url, { ...options, preprocess: preprocessOptions }, request.signal, network);
            } catch (error) {
                lastError = error;
                errors.push('自带取正文：' + messageOf(error));
            }
            if (seam !== undefined && !fetchFailures.has('seam')) {
                // 页面级失败按 URL 记：同一个坏页面不反复打接缝（S-07）。
                const cachedPage = pageFailures.get(url);
                if (cachedPage !== undefined) {
                    lastError = new WebAccessError(cachedPage.message, cachedPage.code);
                    errors.push('宿主 web 服务：' + cachedPage.message);
                } else {
                    let result;
                    try {
                        result = await seam.fetch({ url }, request.signal);
                    } catch (error) {
                        // 接缝这次调用本身没走通（服务没就绪、传输层不通）：这才是通道级
                        // 失败，记下来，后面的 URL 不再反复撞它 —— S-07 保留的「不再试
                        // 确定不可用的通道」，但只限「确定」。
                        rememberFailure(fetchFailures, 'seam', error);
                        lastError = error;
                        errors.push('宿主 web 服务：' + messageOf(error));
                    }
                    if (result !== undefined) {
                        let page;
                        try {
                            page = readSeamPage(result, url, preprocessOptions);
                        } catch (error) {
                            // 拿到了响应、只是这一页不能当正文（拦截页 / 空壳 / 目标站
                            // 拒绝）：页面级失败，只影响这个 URL，不把接缝判死（S-07）。
                            rememberPageFailure(url, error);
                            lastError = error;
                            errors.push('宿主 web 服务：' + messageOf(error));
                        }
                        if (page !== undefined) return page;
                    }
                }
            } else if (fetchFailures.has('seam')) {
                errors.push('宿主 web 服务：' + failureEntryOf(fetchFailures, 'seam').message);
            }
            // 沿用最后一次失败自己的错误码：取正文失败的四类（配置缺失 / 网络不可达 /
            // 目标站拒绝 / 没拿到结果）修法完全不同，包成一句通用错误会丢掉分类（P0-9）。
            throw new WebAccessError(
                `取不到正文 —— ${errors.join('；')}`,
                lastError?.code ?? 'OFFICE_WEB_ERROR',
                { cause: lastError },
            );
        },

        /** 供反馈与 office_help 用的一句话状态。 */
        async describe() {
            const status = await probe();
            if (status.ok) return `内置检索：可用（${status.reason}）`;
            return `内置检索：不可用（${status.reason}）`;
        },

        /** 引擎、通道与解析后的参数，测试和调试用。 */
        options,
    };
}

export { messageOf as webMessageOf };
