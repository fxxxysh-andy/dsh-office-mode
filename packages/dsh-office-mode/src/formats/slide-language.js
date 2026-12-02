/**
 * 幻灯片文字的「语言体检」（第一百三十一轮）。
 *
 * 为什么单独一层：`writing.deai` 面向长文，按段落/千字密度判；演示稿的单位是
 * 「一行标题 + 几条要点」，密度口径失效，而最刺眼的问题恰恰在标题上 ——
 * 「一句话记住这条链」这类提示语不是在讲内容，是在讲「怎么记」。
 *
 * 三类输出：
 *   1. 口号/元话语（L1/L5）：一句话记住、划重点、说白了、先说……；
 *   2. 空泛/营销腔（L2/L6）：闭环、抓手、底层逻辑、最强、天花板……；
 *   3. 固定句式（L3/L4）：不是 A 而是 B、提示语冒号。
 *
 * 只报可解释的匹配与改法，没有分数、不判作者。每条带 suggestion：告诉模型
 * **换成什么**（结论句 / 具体动作 / 数字），而不是让它再猜一遍。
 *
 * @module dsh-office-mode/formats/slide-language
 */

const RULES = [
    {
        code: 'L1',
        label: '口号/提示语',
        severity: 'high',
        re: /一句话(?:记住|讲清|讲透|看懂|说明|总结|概括)|记住这(?:一)?(?:点|条|句|页|张|个)|请记住|划重点|敲黑板|说人话|翻译一下|说白了|说穿了|看完这(?:页|张|篇)|拿走不谢|干货(?:来了|满满)?|必看/g,
        message: '这是在告诉听众「怎么记」，不是在讲内容；放在标题上像培训稿/平台体。',
        suggestion: '标题写本页结论：对象 + 关键数字或变化 + 所以怎样；口号句删掉或移到备注。',
    },
    {
        code: 'L5',
        label: '元话语起手式',
        severity: 'medium',
        re: /(?:先说|直接说|简单说|一句话)[^。！？\n：:]{0,8}[：:]/g,
        message: '先宣布「我要怎么讲」再讲内容，是口播/平台体的起手式。',
        suggestion: '把起手式删掉，直接写结论；一页最多保留一个冒号。',
    },
    {
        code: 'L4',
        label: '提示语冒号',
        severity: 'medium',
        re: /(?:原因|结论|核心|关键|问题|答案|本质|真相|重点|逻辑|前提|事实)(?:不复杂|很简单|只有一个|是|在于)?[：:]/g,
        message: '用「原因：」「核心：」当提示语，先报类别再给内容，读完像在听讲解。',
        suggestion: '删掉提示语，把冒号后的结论提到最前面；确需分层时最多保留一个。',
    },
    {
        code: 'L3',
        label: '对举/翻案腔',
        severity: 'medium',
        re: /(?:不是|并非)[^。！？\n]{1,24}?(?:而是|是)/g,
        message: '「不是 A 而是 B」把对比写成固定骨架；连续出现时像模板。',
        suggestion: '对举只在两侧都成立且真有反差时用；否则直接写后一半的结论。',
    },
    {
        code: 'L2',
        label: '黑话/抽象名词',
        severity: 'medium',
        re: /闭环|抓手|赋能|颗粒度|底层逻辑|组合拳|护城河|心智|势能|全链路|降本增效|破圈|引爆|价值锚点|顶层设计|长期主义|战略定力|生态位/g,
        message: '这些词不指向具体对象或动作，听众听完仍然不知道发生了什么。',
        suggestion: '换成「谁、对什么、做了什么、结果多少」；补不出细节就删掉这半句。',
    },
    {
        code: 'L6',
        label: '最高级/营销腔',
        severity: 'medium',
        re: /最强|绝对|颠覆|革命性|史诗级|天花板|王炸|封神|碾压|降维打击|秒杀/g,
        message: '最高级没有证据支撑时只是口号，反而削弱可信度。',
        suggestion: '用可核对的事实或数字代替：「提升 23%」「覆盖 12 个城市」。',
    },
];

/** 一条规则的匹配：spans 是相对入参文本的 [start, end]。 */
function spansOf(text, re) {
    const out = [];
    const matcher = new RegExp(re.source, re.flags.includes('g') ? re.flags : `${re.flags}g`);
    let match;
    while ((match = matcher.exec(text)) !== null) {
        if (match[0] === '') { matcher.lastIndex += 1; continue; }
        out.push([match.index, match.index + match[0].length]);
        if (out.length >= 8) break;
    }
    return out;
}

function overlaps(one, other) {
    return one[0] < other[1] && one[1] > other[0];
}

/**
 * 体检一段幻灯片文字。
 *
 * @param {string} text 形状里的纯文本（标题或正文）
 * @param {{title?: boolean, max?: number}} [options] title=true 时把标题级问题升为高置信
 * @returns {Array<{code: string, label: string, severity: 'high'|'medium',
 *   text: string, span: [number, number], message: string, suggestion: string}>}
 */
export function reviewSlideText(text, options = {}) {
    const source = typeof text === 'string' ? text : '';
    if (source.trim() === '') return [];
    const isTitle = options.title === true;
    const max = Number.isFinite(options.max) ? Math.max(1, options.max) : 4;
    const accepted = [];
    for (const rule of RULES) {
        for (const span of spansOf(source, rule.re)) {
            if (accepted.some((item) => overlaps(item.span, span))) continue;
            const severity = isTitle && rule.code !== 'L4' && rule.code !== 'L5' ? 'high' : rule.severity;
            accepted.push({
                code: rule.code,
                label: rule.label,
                severity,
                text: source.slice(span[0], span[1]),
                span,
                message: rule.message,
                suggestion: rule.suggestion,
            });
            if (accepted.length >= max) break;
        }
        if (accepted.length >= max) break;
    }
    return accepted.sort((a, b) => a.span[0] - b.span[0]);
}

/**
 * 按页汇总：只留高置信与标题命中，给 `ppt.read` 的 warnings 用。
 * 正文里的中置信黑话不在这里报（逐条看用 `office.ppt.review`）。
 */
export function topSlideLanguageIssues(titleText, bodyTexts, max = 3) {
    const out = [];
    for (const issue of reviewSlideText(titleText, { title: true, max: 2 })) {
        if (issue.severity !== 'high') continue;
        out.push({ where: 'title', ...issue });
    }
    for (const body of bodyTexts) {
        for (const issue of reviewSlideText(body, { title: false, max: 1 })) {
            if (issue.severity !== 'high') continue;
            if (out.some((item) => item.text === issue.text)) continue;
            out.push({ where: 'body', text: issue.text, ...issue });
        }
    }
    return out.slice(0, max);
}
