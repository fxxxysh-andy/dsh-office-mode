/**
 * 缩略图真实路径测试（本机 Pillow）。
 *
 * 这个测试会真的调 python + PIL 生成缩略图；没有 Pillow 时跳过并明确说明，
 * 而不是拿原图冒充缩略图。
 *
 * 跑法：node test/gallery-thumb.mjs
 */
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { deflateSync } from 'node:zlib';
import { createGallery, createGalleryThumbnailer, createPillowThumbnailer, hashBytes } from '../src/gallery.js';
import { sniffImageBytes } from '../src/image-source.js';

const execFileAsync = promisify(execFile);
const FFMPEG = process.env.FFMPEG_PATH || 'ffmpeg';

const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n += 1) {
        let c = n;
        for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        table[n] = c >>> 0;
    }
    return table;
})();

function crc32(buffer) {
    let crc = 0xffffffff;
    for (const byte of buffer) crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
    const length = Buffer.alloc(4);
    length.writeUInt32BE(data.length);
    const body = Buffer.concat([Buffer.from(type, 'ascii'), data]);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(crc32(body));
    return Buffer.concat([length, body, crc]);
}

function pngOf(width, height) {
    const ihdr = Buffer.alloc(13);
    ihdr.writeUInt32BE(width, 0);
    ihdr.writeUInt32BE(height, 4);
    ihdr[8] = 8;
    ihdr[9] = 2;
    const stride = width * 3 + 1;
    const raw = Buffer.alloc(stride * height);
    for (let y = 0; y < height; y += 1) {
        raw[y * stride] = 0;
        for (let x = 0; x < width; x += 1) {
            const at = y * stride + 1 + x * 3;
            raw[at] = 40 + (x * 7) % 200;
            raw[at + 1] = 90 + (y * 5) % 150;
            raw[at + 2] = 160;
        }
    }
    return Buffer.concat([
        Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
        chunk('IHDR', ihdr),
        chunk('IDAT', deflateSync(raw)),
        chunk('IEND', Buffer.alloc(0)),
    ]);
}

// AVIF 最小样本：ftyp + meta/iprp/ipco/ispe（只够嗅探读宽高，不解码）。
function boxOf(type, payload) {
    const head = Buffer.alloc(8);
    head.writeUInt32BE(8 + payload.length, 0);
    head.write(type, 4, 'ascii');
    return Buffer.concat([head, payload]);
}

function fullBoxOf(type, payload) {
    return boxOf(type, Buffer.concat([Buffer.alloc(4), payload]));
}

function avifOf(width, height) {
    const ispe = Buffer.alloc(8);
    ispe.writeUInt32BE(width, 0);
    ispe.writeUInt32BE(height, 4);
    const ftyp = boxOf('ftyp', Buffer.concat([
        Buffer.from('avif', 'ascii'), Buffer.alloc(4), Buffer.from('mif1miaf', 'ascii'),
    ]));
    return Buffer.concat([ftyp, fullBoxOf('meta', boxOf('iprp', boxOf('ipco', fullBoxOf('ispe', ispe))))]);
}

const root = await mkdtemp(join(tmpdir(), 'dsh-gallery-thumb-'));
const source = join(root, 'big.png');
await writeFile(source, pngOf(1200, 800));

const thumbnailer = createPillowThumbnailer();
const probe = await thumbnailer({ sourcePath: source, targetPath: join(root, 'probe.jpg'), maxSide: 48 });
if (probe.ok !== true) {
    console.log('skip：本机 Pillow 不可用，没有跑真实缩略图路径');
    console.log('     ' + probe.reason);
    await rm(root, { recursive: true, force: true });
    process.exitCode = 0;
} else {
    const gallery = createGallery({ root: join(root, 'gallery'), cwd: root, roots: [root], thumbnailer });
    const added = await gallery.addFromPath(source);
    assert.equal(added.ok, true, JSON.stringify(added));
    assert.equal(added.thumb, undefined, '有真缩略图时不应返回 thumb 失败原因');
    assert.match(added.item.thumb, /^thumbs\/[0-9a-f]{64}\.jpg$/);

    const thumbBytes = await readFile(join(gallery.root, added.item.thumb));
    assert.ok(thumbBytes.length > 0, '缩略图不能是空文件');
    const sniffed = sniffImageBytes(thumbBytes);
    assert.equal(sniffed?.mime, 'image/jpeg', '缩略图必须是真 JPEG');
    assert.ok((sniffed.width ?? 0) <= 480 && (sniffed.height ?? 0) <= 480, '缩略图长边不超过 480');

    const status = await gallery.status();
    assert.equal(status.counts.withThumb, 1);
    console.log('ok   真实 Pillow 缩略图：' + sniffed.width + '×' + sniffed.height + '，' + thumbBytes.length + ' 字节');

    // AVIF：Pillow 能读就照常出缩略图；读不了（Pillow 11.1 没有 AVIF 支持、也没装插件）
    // 就必须只存原图、thumb 记 null —— 不能拿原图顶替缩略图。
    const avifBytes = avifOf(640, 480);
    const avifPath = join(root, 'sample.avif');
    await writeFile(avifPath, avifBytes);
    const avifProbe = await thumbnailer({ sourcePath: avifPath, targetPath: join(root, 'probe-avif.jpg'), maxSide: 48 });
    const avifAdded = await gallery.addFromPath(avifPath);
    assert.equal(avifAdded.ok, true, JSON.stringify(avifAdded));
    assert.equal(avifAdded.item.mediaType, 'image/avif');
    assert.equal(avifAdded.item.width, 640);
    assert.equal(avifAdded.item.height, 480);
    const originalAvif = await readFile(join(gallery.root, 'originals', hashBytes(avifBytes) + '.avif'));
    assert.equal(hashBytes(originalAvif), hashBytes(avifBytes), '原图字节必须原样保存');

    if (avifProbe.ok === true) {
        assert.match(String(avifAdded.item.thumb ?? ''), /^thumbs\/[0-9a-f]{64}\.jpg$/, 'Pillow 能读 AVIF 时应有真缩略图');
        const avifThumb = await readFile(join(gallery.root, avifAdded.item.thumb));
        assert.equal(sniffImageBytes(avifThumb)?.mime, 'image/jpeg');
        console.log('ok   Pillow 能读 AVIF：已生成真 JPEG 缩略图');
    } else {
        assert.equal(avifAdded.item.thumb, null, 'Pillow 读不了 AVIF 时 thumb 必须是 null');
        assert.equal(avifAdded.thumb.ok, false, '失败原因要如实回执');
        assert.ok(String(avifAdded.thumb.reason ?? '').length > 0, '失败原因不能为空');
        assert.match(String(avifAdded.thumb.reason), /Pillow/);
        const why = String(avifProbe.reason ?? '').replace(/\s+/g, ' ').slice(0, 80);
        console.log('ok   Pillow 读不了 AVIF（' + why + '…）：原图照存、thumb=null');
    }
    // ffmpeg 真解码：上面的 sample.avif 只是「够嗅探」的壳，ffmpeg 也解不了。
    // 这里用 ffmpeg 从 PNG 编一张真 AVIF，再验证组合缩略图器（AVIF 先 ffmpeg）
    // 能生成真 JPEG。CI 没有 ffmpeg / 没有 AV1 编码器时明确跳过。
    let ffmpegUsable = false;
    try {
        await execFileAsync(FFMPEG, ['-version'], { timeout: 10000, windowsHide: true });
        ffmpegUsable = true;
    } catch {
        console.log('skip：本机没有 ffmpeg，真 AVIF 缩略图未测（组合器会如实回执失败）');
    }
    if (ffmpegUsable) {
        const realAvif = join(root, 'real.avif');
        let encoded = false;
        try {
            await execFileAsync(FFMPEG, [
                '-hide_banner', '-v', 'error', '-y',
                '-i', source,
                '-c:v', 'libaom-av1', '-crf', '32', '-still-picture', '1', '-frames:v', '1',
                realAvif,
            ], { timeout: 60000, windowsHide: true, maxBuffer: 2 * 1024 * 1024 });
            encoded = true;
        } catch (error) {
            console.log('skip：ffmpeg 没有可用的 AV1 编码器，真 AVIF 缩略图未测（' + String(error?.message ?? error).slice(0, 80) + '…）');
        }
        if (encoded) {
            const combo = createGalleryThumbnailer({ ffmpeg: { ffmpeg: FFMPEG } });
            const comboProbe = await combo({ sourcePath: realAvif, targetPath: join(root, 'probe-real-avif.jpg'), maxSide: 480 });
            assert.equal(comboProbe.ok, true, JSON.stringify(comboProbe));
            const realGallery = createGallery({ root: join(root, 'gallery-real-avif'), cwd: root, roots: [root], thumbnailer: combo });
            const realAdded = await realGallery.addFromPath(realAvif);
            assert.equal(realAdded.ok, true, JSON.stringify(realAdded));
            assert.equal(realAdded.item.mediaType, 'image/avif');
            assert.match(String(realAdded.item.thumb ?? ''), /^thumbs\/[0-9a-f]{64}\.jpg$/, '真 AVIF 应由 ffmpeg 生成 JPEG 缩略图');
            const realThumb = await readFile(join(realGallery.root, realAdded.item.thumb));
            const realSniff = sniffImageBytes(realThumb);
            assert.equal(realSniff?.mime, 'image/jpeg');
            assert.ok((realSniff.width ?? 0) <= 480 && (realSniff.height ?? 0) <= 480, '缩略图长边不超过 480');
            console.log('ok   ffmpeg 真 AVIF：已生成真 JPEG 缩略图 ' + realSniff.width + '×' + realSniff.height);
        }
    }
    console.log('缩略图路径测试完成');
    await rm(root, { recursive: true, force: true });
}
