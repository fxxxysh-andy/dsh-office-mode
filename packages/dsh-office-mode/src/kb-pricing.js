/**
 * 模型价格表（USD / 1M tokens），数据来自 https://models.dev/ 。
 *
 * 为什么内嵌而不是运行时抓：插件零依赖、可离线；「预估要花多少钱」不该依赖外网。
 * 价格是慢变量，随版本更新一次表就够；表里没有的模型如实返回「未知」或
 * 「按 provider 默认档估算」，绝不按 0 计（0 会被当成免费）。
 *
 * 维护：curl -sS https://models.dev/api.json（约 6.8 MB，顶层就是 {providerId: provider}）。
 * cost 单位经官方 README 确认是 USD / 1M tokens。
 *
 * 口径：
 *   - input / output 必填；cacheRead / cacheWrite 为 null = 该模型不单独计价；
 *   - tier 是分段计价（prompt 超过 aboveContext 后跳档）；
 *   - 聚合商（openrouter 等）条目只作参考，不做 provider 默认档。
 */

/** 价格表抓取时间与来源（回执里能说清数据有多旧）。 */
export const KB_PRICING_SOURCE = {
    url: 'https://models.dev/api.json',
    fetchedAt: '2026-11-22T06:34:52Z',
};

/** 一手 provider → 默认档（只在该 provider 下找不到具体 model 时用，结果标 estimated）。 */
export const KB_PROVIDER_DEFAULT_PRICES = {
  "deepseek": {"basis":"deepseek-flash","name":"DeepSeek V4.1 Flash 1017","input":0.15,"output":0.6,"cacheRead":0.003,"cacheWrite":null},
  "anthropic": {"basis":"claude-sonnet-5-5","name":"Claude Sonnet 5.5","input":2,"output":10,"cacheRead":0.1,"cacheWrite":2.5},
  "openai": {"basis":"gpt-5","name":"GPT-5","input":1.25,"output":10,"cacheRead":0.125,"cacheWrite":null},
  "google": {"basis":"gemini-2.5-flash","name":"Gemini 2.5 Flash","input":0.3,"output":2.5,"cacheRead":0.03,"cacheWrite":null},
  "xai": {"basis":"grok-4.3","name":"Grok 4.3","input":1.25,"output":2.5,"cacheRead":0.2,"cacheWrite":null},
  "moonshotai": {"basis":"kimi-k2.6","name":"Kimi K2.6","input":0.95,"output":4,"cacheRead":0.16,"cacheWrite":null},
  "alibaba": {"basis":"qwen3.7-plus","name":"Qwen3.7 Plus","input":0.4,"output":1.6,"cacheRead":0.08,"cacheWrite":0.5},
  "zhipuai": {"basis":"glm-4.6","name":"GLM-4.6","input":0.6,"output":2.2,"cacheRead":0.11,"cacheWrite":0},
  "minimax": {"basis":"MiniMax-M3","name":"MiniMax-M3","input":0.3,"output":1.2,"cacheRead":0.06,"cacheWrite":null},
  "mistral": {"basis":"mistral-large-latest","name":"Mistral Large (latest)","input":0.7,"output":2.1,"cacheRead":0.07,"cacheWrite":null},
  "meta": {"basis":"muse-spark-1.3","name":"Muse Spark 1.3","input":1.25,"output":4.25,"cacheRead":0.15,"cacheWrite":null},
  "cohere": {"basis":"command-a-plus-05-2026","name":"Command A Plus","input":2.5,"output":10,"cacheRead":null,"cacheWrite":null}
};

/** 表结构：key = 模型 id（小写），value = { provider, name, input, output, cacheRead, cacheWrite, tier? }。 */
export const KB_MODEL_PRICES = {
  "deepseek-flash": {"provider":"deepseek","name":"DeepSeek V4.1 Flash 1017","input":0.15,"output":0.6,"cacheRead":0.003,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true},
  "deepseek-v4-pro": {"provider":"deepseek","name":"DeepSeek V4 Pro","input":0.66,"output":1.98,"cacheRead":0.022,"cacheWrite":null,"context":1048576,"reasoning":true},
  "deepseek-v4-flash": {"provider":"deepseek","name":"DeepSeek V4 Flash","input":0.15,"output":0.6,"cacheRead":0.003,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true,"status":"deprecated"},
  "claude-sonnet-5-5": {"provider":"anthropic","name":"Claude Sonnet 5.5","input":2,"output":10,"cacheRead":0.1,"cacheWrite":2.5,"context":1000000,"reasoning":true,"vision":true},
  "claude-sonnet-4-6": {"provider":"anthropic","name":"Claude Sonnet 4.6","input":3,"output":15,"cacheRead":0.3,"cacheWrite":3.75,"context":1000000,"reasoning":true,"vision":true},
  "claude-sonnet-4-5": {"provider":"anthropic","name":"Claude Sonnet 4.5 (latest)","input":3,"output":15,"cacheRead":0.3,"cacheWrite":3.75,"context":200000,"reasoning":true,"vision":true,"status":"deprecated"},
  "claude-opus-5-5": {"provider":"anthropic","name":"Claude Opus 5.5","input":4,"output":20,"cacheRead":0.2,"cacheWrite":5,"context":1000000,"reasoning":true,"vision":true},
  "claude-opus-4-6": {"provider":"anthropic","name":"Claude Opus 4.6","input":5,"output":25,"cacheRead":0.5,"cacheWrite":6.25,"context":1000000,"reasoning":true,"vision":true},
  "claude-haiku-5-5": {"provider":"anthropic","name":"Claude Haiku 5.5","input":0.1,"output":0.5,"cacheRead":0.01,"cacheWrite":0.125,"context":1000000,"reasoning":true,"vision":true,"tier":{"aboveContext":100000,"input":0.5,"output":2.5,"cacheRead":0.05,"cacheWrite":0.625}},
  "claude-haiku-4-5": {"provider":"anthropic","name":"Claude Haiku 4.5 (latest)","input":1,"output":5,"cacheRead":0.1,"cacheWrite":1.25,"context":200000,"reasoning":true,"vision":true},
  "gpt-5.6": {"provider":"openai","name":"GPT-5.6","input":4,"output":20,"cacheRead":0.4,"cacheWrite":5,"context":1050000,"reasoning":true,"vision":true,"tier":{"aboveContext":272000,"input":8,"output":30,"cacheRead":0.8,"cacheWrite":10}},
  "gpt-5": {"provider":"openai","name":"GPT-5","input":1.25,"output":10,"cacheRead":0.125,"cacheWrite":null,"context":400000,"reasoning":true,"vision":true},
  "gpt-4.1": {"provider":"openai","name":"GPT-4.1","input":2,"output":8,"cacheRead":0.5,"cacheWrite":null,"context":1047576,"vision":true},
  "gpt-4o": {"provider":"openai","name":"GPT-4o","input":2.5,"output":10,"cacheRead":1.25,"cacheWrite":null,"context":128000,"vision":true},
  "o3": {"provider":"openai","name":"o3","input":2,"output":8,"cacheRead":0.5,"cacheWrite":null,"context":200000,"reasoning":true,"vision":true},
  "o4-mini": {"provider":"openai","name":"o4-mini","input":1.1,"output":4.4,"cacheRead":0.275,"cacheWrite":null,"context":200000,"reasoning":true,"vision":true,"status":"deprecated"},
  "gemini-4-argon": {"provider":"google","name":"Gemini 4 Argon","input":2,"output":10,"cacheRead":0.1,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true},
  "gemini-3.1-pro-preview": {"provider":"google","name":"Gemini 3.1 Pro Preview","input":2,"output":12,"cacheRead":0.2,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true,"tier":{"aboveContext":200000,"input":4,"output":18,"cacheRead":0.4,"cacheWrite":null}},
  "gemini-3.8-flash": {"provider":"google","name":"Gemini 3.8 Flash","input":0.75,"output":3.75,"cacheRead":0.075,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true},
  "gemini-2.5-pro": {"provider":"google","name":"Gemini 2.5 Pro","input":1.25,"output":10,"cacheRead":0.125,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true,"tier":{"aboveContext":200000,"input":2.5,"output":15,"cacheRead":0.25,"cacheWrite":null}},
  "gemini-2.5-flash": {"provider":"google","name":"Gemini 2.5 Flash","input":0.3,"output":2.5,"cacheRead":0.03,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true},
  "grok-4.7": {"provider":"xai","name":"Grok 4.7","input":2,"output":6,"cacheRead":0.5,"cacheWrite":null,"context":500000,"reasoning":true,"vision":true,"tier":{"aboveContext":200000,"input":4,"output":12,"cacheRead":1,"cacheWrite":null}},
  "grok-4.3": {"provider":"xai","name":"Grok 4.3","input":1.25,"output":2.5,"cacheRead":0.2,"cacheWrite":null,"context":1000000,"reasoning":true,"vision":true,"tier":{"aboveContext":200000,"input":2.5,"output":5,"cacheRead":0.4,"cacheWrite":null}},
  "grok-4.20-0309-reasoning": {"provider":"xai","name":"Grok 4.20 (Reasoning)","input":1.25,"output":2.5,"cacheRead":0.2,"cacheWrite":null,"context":1000000,"reasoning":true,"vision":true,"tier":{"aboveContext":200000,"input":2.5,"output":5,"cacheRead":0.4,"cacheWrite":null}},
  "kimi-k3.1-pro": {"provider":"moonshotai","name":"Kimi K3.1 Pro","input":2,"output":10,"cacheRead":0.2,"cacheWrite":2,"context":1048576,"reasoning":true,"vision":true},
  "kimi-k3": {"provider":"moonshotai","name":"Kimi K3","input":3,"output":15,"cacheRead":0.3,"cacheWrite":3,"context":1048576,"reasoning":true,"vision":true},
  "kimi-k2.6": {"provider":"moonshotai","name":"Kimi K2.6","input":0.95,"output":4,"cacheRead":0.16,"cacheWrite":null,"context":262144,"reasoning":true,"vision":true},
  "kimi-k2.7-code": {"provider":"moonshotai","name":"Kimi K2.7 Code","input":0.95,"output":4,"cacheRead":0.19,"cacheWrite":null,"context":262144,"reasoning":true,"vision":true},
  "qwen3.8-max": {"provider":"alibaba","name":"Qwen3.8 Max","input":2,"output":6,"cacheRead":0.25,"cacheWrite":2.5,"context":1000000,"reasoning":true,"vision":true},
  "qwen3.7-plus": {"provider":"alibaba","name":"Qwen3.7 Plus","input":0.4,"output":1.6,"cacheRead":0.08,"cacheWrite":0.5,"context":1000000,"reasoning":true,"vision":true,"tier":{"aboveContext":256000,"input":1.2,"output":4.8,"cacheRead":0.24,"cacheWrite":1.5}},
  "qwen3.8-flash": {"provider":"alibaba","name":"Qwen3.8 Flash","input":0.15,"output":0.47,"cacheRead":0.016,"cacheWrite":0.2,"context":1000000,"reasoning":true,"vision":true},
  "qwen-plus": {"provider":"alibaba","name":"Qwen Plus","input":0.4,"output":1.2,"cacheRead":0.08,"cacheWrite":0.5,"context":1000000,"reasoning":true,"tier":{"aboveContext":256000,"input":1.2,"output":3.6,"cacheRead":0.24,"cacheWrite":1.5}},
  "glm-5.3": {"provider":"zhipuai","name":"GLM-5.3","input":1.19516,"output":4.18306,"cacheRead":0.29879,"cacheWrite":0,"context":1000000,"reasoning":true},
  "glm-4.6": {"provider":"zhipuai","name":"GLM-4.6","input":0.6,"output":2.2,"cacheRead":0.11,"cacheWrite":0,"context":204800,"reasoning":true},
  "glm-5.3-flash": {"provider":"zhipuai","name":"GLM-5.3-Flash","input":0.11952,"output":0.41831,"cacheRead":0.03436,"cacheWrite":0,"context":1000000,"reasoning":true,"vision":true},
  "MiniMax-M3": {"provider":"minimax","name":"MiniMax-M3","input":0.3,"output":1.2,"cacheRead":0.06,"cacheWrite":null,"context":1000000,"reasoning":true,"vision":true,"tier":{"aboveContext":512000,"input":0.6,"output":2.4,"cacheRead":0.12,"cacheWrite":null}},
  "MiniMax-M3.1-Flash": {"provider":"minimax","name":"MiniMax-M3.1-Flash","input":0.15,"output":0.6,"cacheRead":0.015,"cacheWrite":null,"context":1000000,"reasoning":true,"vision":true},
  "MiniMax-M2": {"provider":"minimax","name":"MiniMax-M2","input":0.3,"output":1.2,"cacheRead":null,"cacheWrite":null,"context":204800,"reasoning":true,"status":"deprecated"},
  "mistral-large-latest": {"provider":"mistral","name":"Mistral Large (latest)","input":0.7,"output":2.1,"cacheRead":0.07,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true,"status":"beta"},
  "mistral-large-2512": {"provider":"mistral","name":"Mistral Large 3","input":0.5,"output":1.5,"cacheRead":0.05,"cacheWrite":null,"context":262144,"vision":true},
  "mistral-small-latest": {"provider":"mistral","name":"Mistral Small (latest)","input":0.15,"output":0.6,"cacheRead":0.015,"cacheWrite":null,"context":262144,"reasoning":true,"vision":true},
  "codestral-latest": {"provider":"mistral","name":"Codestral (latest)","input":0.3,"output":0.9,"cacheRead":0.03,"cacheWrite":null,"context":256000},
  "muse-spark-1.3": {"provider":"meta","name":"Muse Spark 1.3","input":1.25,"output":4.25,"cacheRead":0.15,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true},
  "muse-wonder-1.0": {"provider":"meta","name":"Muse Wonder","input":4,"output":20,"cacheRead":0.2,"cacheWrite":null,"context":1048576,"reasoning":true,"vision":true},
  "meta-llama/llama-4-maverick": {"provider":"openrouter","name":"Llama 4 Maverick","input":0.35,"output":1,"cacheRead":0.17,"cacheWrite":null,"context":524288,"vision":true},
  "meta-llama/llama-4-scout": {"provider":"openrouter","name":"Llama 4 Scout","input":0.1,"output":0.3,"cacheRead":null,"cacheWrite":null,"context":327680,"vision":true},
  "command-a-plus-05-2026": {"provider":"cohere","name":"Command A Plus","input":2.5,"output":10,"cacheRead":null,"cacheWrite":null,"context":128000,"reasoning":true,"vision":true},
  "command-a-03-2025": {"provider":"cohere","name":"Command A","input":2.5,"output":10,"cacheRead":null,"cacheWrite":null,"context":256000},
  "command-r7b-12-2024": {"provider":"cohere","name":"Command R7B","input":0.0375,"output":0.15,"cacheRead":null,"cacheWrite":null,"context":128000}
};
/** 常见别名：网关 / 宿主里的写法与 models.dev 的 id 不一致时在这里对齐。 */
export const KB_MODEL_ALIASES = {};

const DATE_SUFFIX = /-(?:\d{8}|\d{4}-\d{2}-\d{2})$/;

function normalizeId(value) {
    return String(value ?? '').trim().toLowerCase();
}

/** 去掉一层 vendor 前缀（openai/gpt-5 → gpt-5），只去一层，保留 meta-llama/... 这类。 */
function withoutVendorPrefix(id) {
    const slash = id.indexOf('/');
    return slash < 0 ? id : id.slice(slash + 1);
}

function lookup(id) {
    if (id === '') return null;
    const exact = KB_MODEL_PRICES[id];
    if (exact !== undefined) return { key: id, entry: exact };
    const dated = id.replace(DATE_SUFFIX, '');
    if (dated !== id && KB_MODEL_PRICES[dated] !== undefined) return { key: dated, entry: KB_MODEL_PRICES[dated] };
    // 版本后缀（gpt-4.1-2025-04-14 / claude-…-latest）：表里 key 是它的前缀，取最长。
    let best = '';
    for (const key of Object.keys(KB_MODEL_PRICES)) {
        if (key.length > best.length && id.startsWith(key)) best = key;
    }
    return best === '' ? null : { key: best, entry: KB_MODEL_PRICES[best] };
}

function priceOf(entry, { tiered = false, basis = '' } = {}) {
    const input = Number(entry.input);
    const output = Number(entry.output);
    if (!Number.isFinite(input) || !Number.isFinite(output)) return null;
    return {
        provider: String(entry.provider ?? ''),
        model: String(entry.name ?? ''),
        input,
        output,
        cacheRead: Number.isFinite(Number(entry.cacheRead)) ? Number(entry.cacheRead) : null,
        cacheWrite: Number.isFinite(Number(entry.cacheWrite)) ? Number(entry.cacheWrite) : null,
        tiered,
        estimated: basis !== '',
        basis,
    };
}

/**
 * 查一个模型的单价。
 * @param {string} model 模型 id（大小写 / vendor 前缀 / 日期后缀都容忍）
 * @param {{provider?: string, inputTokens?: number}} [options]
 *   provider 提示用于同 id 多 provider 时优选；inputTokens 用于分段计价跳档。
 * @returns {object|null} 表里没有、provider 也不认识时返回 null（UI 必须显示「未知」）。
 */
export function kbPriceFor(model, { provider = '', inputTokens = null } = {}) {
    const raw = normalizeId(model);
    if (raw === '') return null;
    const hint = normalizeId(provider);
    const alias = KB_MODEL_ALIASES[raw];
    const candidates = [];
    for (const id of [alias ?? raw, withoutVendorPrefix(alias ?? raw)]) {
        const hit = lookup(id);
        if (hit !== null) candidates.push(hit);
    }
    if (candidates.length > 0) {
        // 同 id 价差：按本次 provider 取，取不到用第一条（字面量里一手 provider 在前）。
        const picked = (hint === '' ? null : candidates.find((item) => normalizeId(item.entry.provider) === hint)) ?? candidates[0];
        const entry = picked.entry;
        if (inputTokens !== null && Number.isFinite(inputTokens) && entry.tier !== undefined && entry.tier !== null
            && Number.isFinite(entry.tier.aboveContext) && inputTokens > entry.tier.aboveContext) {
            return priceOf({
                provider: entry.provider, name: entry.name,
                input: entry.tier.input, output: entry.tier.output,
                cacheRead: entry.tier.cacheRead, cacheWrite: entry.tier.cacheWrite,
            }, { tiered: true });
        }
        return priceOf(entry);
    }
    // 未知 model：认识 provider 就按该 provider 默认档估算，并标 estimated。
    if (hint !== '' && KB_PROVIDER_DEFAULT_PRICES[hint] !== undefined) {
        return priceOf(KB_PROVIDER_DEFAULT_PRICES[hint], { basis: 'provider-default:' + hint });
    }
    return null;
}
