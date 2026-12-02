/**
 * 图片魔数的嗅探（PNG / JPEG / GIF / WebP / AVIF），只认字节、不碰文件、不联网。
 *
 * 单独成一个模块是为了**切断循环依赖**：图库与图片资产都要用嗅探，
 * 但 image-source 还要用 web.js（取图通道），而 web.js 又依赖 config.js；
 * config.js 反过来要读 memory.js 的 DEFAULT_MEMORY_DIR。图库→image-source→web→config→memory
 * 这条链在 config 先执行时会把 memory 尚未初始化的绑定读成 TDZ 错误（第九十二轮修）。
 * 嗅探本身是纯函数，放这里谁都能直接 import，不拖任何人下水。
 *
 * AVIF 走 ISO BMFF（ftyp + meta > iprp > ipco > ispe），尺寸只是「给 MAX_PIXELS 与
 * 展示用的事实」：解析不到就如实给 width:null / height:null，绝不抛异常。
 * HEIC/HEIF 认得出但不收（浏览器多半不能显示，Pillow 默认也读不了），
 * 拒绝原因由 sniffUnsupportedImage 单独给出，不进 sniffImageBytes 的返回值——
 * 否则 image-source / image-asset 那些只判 undefined 的调用方会把它当成可用图片。
 *
 * @module dsh-office-mode/image-bytes
 */

/** ISO BMFF / HEIF 的品牌（brand）分组：认识它们是为了「收哪些、拒哪些」。 */
const AVIF_BRANDS = new Set(['avif', 'avis']);
const HEIF_BRANDS = new Set(['heic', 'heix', 'hevc', 'hevx', 'mif1', 'msf1', 'heif']);

/** ISO BMFF 的 4 字符类型码。 */
function fourCcOf(bytes, at) {
    return String.fromCharCode(bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]);
}

/**
 * 读一个 ISO BMFF box 头（size + type）。size 支持 32 位、64 位（size=1，largesize）
 * 与「到文件末尾」（size=0）。越界、尺寸自相矛盾时返回 null —— 嗅探器只认能看懂的
 * 输入，坏文件不抛异常。
 */
function boxAt(bytes, view, at, limit) {
    if (at + 8 > limit) return null;
    let size = view.getUint32(at);
    const type = fourCcOf(bytes, at + 4);
    let header = 8;
    if (size === 1) {
        if (at + 16 > limit) return null;
        size = view.getUint32(at + 8) * 0x100000000 + view.getUint32(at + 12);
        header = 16;
    } else if (size === 0) {
        size = limit - at;
    }
    if (size < header || at + size > limit) return null;
    return { type, payload: at + header, end: at + size };
}

/** 在一段 box 序列里找第一个指定类型的子 box（只走一层，不递归）。 */
function findChildBox(bytes, view, start, limit, wanted) {
    let at = start;
    while (at + 8 <= limit) {
        const box = boxAt(bytes, view, at, limit);
        if (box === null) return null;
        if (box.type === wanted) return box;
        at = box.end;
    }
    return null;
}

/** ftyp 的 major_brand + compatible_brands；不是 ISO BMFF 就没有品牌表。 */
function brandListOf(bytes, view) {
    if (bytes.length < 16 || fourCcOf(bytes, 4) !== 'ftyp') return null;
    const box = boxAt(bytes, view, 0, bytes.length);
    if (box === null || box.payload + 8 > box.end) return null;
    const brands = [fourCcOf(bytes, box.payload)];
    for (let at = box.payload + 8; at + 4 <= box.end; at += 4) brands.push(fourCcOf(bytes, at));
    return brands;
}

/**
 * 从 meta > iprp > ipco > ispe 读像素尺寸。
 *
 * 一张 AVIF 可以有多个 ispe（主图之外还有缩略图）。取面积最大的那个：主图通常最大，
 * 这样 MAX_PIXELS 检查不会被缩略图的尺寸骗过。任何一层缺失都返回 null。
 */
function avifPixelSize(bytes, view) {
    let at = 0;
    while (at + 8 <= bytes.length) {
        const box = boxAt(bytes, view, at, bytes.length);
        if (box === null) return null;
        if (box.type === 'meta') {
            // meta 是 FullBox：payload 前 4 字节是 version/flags，子 box 从 +4 开始。
            if (box.payload + 4 > box.end) return null;
            const iprp = findChildBox(bytes, view, box.payload + 4, box.end, 'iprp');
            const ipco = iprp === null ? null : findChildBox(bytes, view, iprp.payload, iprp.end, 'ipco');
            if (ipco === null) return null;
            let best = null;
            let itemAt = ipco.payload;
            while (itemAt + 8 <= ipco.end) {
                const item = boxAt(bytes, view, itemAt, ipco.end);
                if (item === null) break;
                if (item.type === 'ispe' && item.payload + 12 <= item.end) {
                    // ispe 也是 FullBox：4 字节 version/flags 之后是两个 big-endian uint32。
                    const width = view.getUint32(item.payload + 4);
                    const height = view.getUint32(item.payload + 8);
                    if (width > 0 && height > 0 && (best === null || width * height > best.width * best.height)) {
                        best = { width, height };
                    }
                }
                itemAt = item.end;
            }
            return best;
        }
        at = box.end;
    }
    return null;
}

/** 图片魔数嗅探：认得 PNG / JPEG / GIF / WebP / AVIF，并读出像素尺寸。 */
export function sniffImageBytes(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
        return { mime: 'image/png', ext: 'png', width: view.getUint32(16), height: view.getUint32(20) };
    }
    if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
        // JPEG：扫段找 SOF0/SOF2。
        let at = 2;
        while (at + 9 < bytes.length) {
            if (bytes[at] !== 0xff) { at += 1; continue; }
            const marker = bytes[at + 1];
            const length = view.getUint16(at + 2);
            if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
                return { mime: 'image/jpeg', ext: 'jpeg', height: view.getUint16(at + 5), width: view.getUint16(at + 7) };
            }
            if (length <= 0) break;
            at += 2 + length;
        }
        return { mime: 'image/jpeg', ext: 'jpeg', width: null, height: null };
    }
    if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
        return { mime: 'image/gif', ext: 'gif', width: view.getUint16(6, true), height: view.getUint16(8, true) };
    }
    if (bytes.length >= 30 && bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46
        && bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50) {
        const fourcc = String.fromCharCode(bytes[12], bytes[13], bytes[14], bytes[15]);
        // VP8X（扩展格式）：24 位宽高（存的是 宽-1 / 高-1）。
        if (fourcc === 'VP8X' && bytes.length >= 30) {
            const width = 1 + (bytes[24] | (bytes[25] << 8) | (bytes[26] << 16));
            const height = 1 + (bytes[27] | (bytes[28] << 8) | (bytes[29] << 16));
            return { mime: 'image/webp', ext: 'webp', width, height };
        }
        // 有损 WebP（VP8 ）：块头后是帧头，宽高各 14 位小端（帧起点的 26 / 28）。
        if (fourcc === 'VP8 ' && bytes.length >= 30) {
            const width = (bytes[26] | (bytes[27] << 8)) & 0x3fff;
            const height = (bytes[28] | (bytes[29] << 8)) & 0x3fff;
            return { mime: 'image/webp', ext: 'webp', width: width || null, height: height || null };
        }
        // 无损 WebP（VP8L）：0x2f 签名后 4 字节，低 14 位宽、高 14 位高（都存 值-1）。
        if (fourcc === 'VP8L' && bytes.length >= 25 && bytes[20] === 0x2f) {
            const bits = bytes[21] | (bytes[22] << 8) | (bytes[23] << 16) | (bytes[24] << 24);
            return { mime: 'image/webp', ext: 'webp', width: (bits & 0x3fff) + 1, height: ((bits >>> 14) & 0x3fff) + 1 };
        }
        return { mime: 'image/webp', ext: 'webp', width: null, height: null };
    }
    if (bytes.length >= 16 && bytes[4] === 0x66 && bytes[5] === 0x74 && bytes[6] === 0x79 && bytes[7] === 0x70) {
        // ISO BMFF：major_brand 或任一 compatible_brand 是 avif/avis 才算 AVIF。
        // animate AVIF 的主品牌常是 avis（序列），对外仍是 image/avif。
        const brands = brandListOf(bytes, view);
        if (brands !== null && brands.some((brand) => AVIF_BRANDS.has(brand))) {
            const size = avifPixelSize(bytes, view);
            return { mime: 'image/avif', ext: 'avif', width: size?.width ?? null, height: size?.height ?? null };
        }
    }
    return undefined;
}

/**
 * 认得出、但明确不入库的图片容器：目前只有 HEIC/HEIF。
 *
 * 为什么不并进 sniffImageBytes：它的契约是「能入库的位图才返回对象」，image-source 与
 * image-asset 都只靠 undefined 判拒绝。HEIC 若从嗅探里返回对象，那些地方就会把它
 * 当成可用图片对外发。所以拒绝原因走这个函数，由图库在拒绝时取用。
 *
 * @returns {{mime:string, ext:string, brand:string, reason:string}|undefined}
 */
export function sniffUnsupportedImage(bytes) {
    if (bytes.length < 16) return undefined;
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const brands = brandListOf(bytes, view);
    if (brands === null) return undefined;
    if (brands.some((brand) => AVIF_BRANDS.has(brand))) return undefined;
    const brand = brands.find((item) => HEIF_BRANDS.has(item));
    if (brand === undefined) return undefined;
    const heic = brand === 'heic' || brand === 'heix' || brand === 'hevc' || brand === 'hevx';
    return {
        mime: heic ? 'image/heic' : 'image/heif',
        ext: heic ? 'heic' : 'heif',
        brand,
        reason: 'HEIC/HEIF 不入库：浏览器一般不能直接显示，本机 Pillow 默认也读不了（没有 pillow-heif 插件），'
            + '没法生成缩略图，收了只会显示裂图；请先转成 PNG / JPEG / WebP / AVIF 再上传。',
    };
}
