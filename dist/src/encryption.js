/**
 * .xlsx のパスワード暗号化 (ECMA-376 Agile Encryption) と復号。
 *
 * 構造:
 *  - 暗号化された .xlsx は CFB (Compound File Binary, OLE2) コンテナ
 *    - ストリーム "EncryptionInfo"  : version(4) + flags(4) + XML
 *    - ストリーム "EncryptedPackage": 8 バイトの平文長 + AES-CBC 暗号文
 *  - 鍵導出 (Agile):
 *      H0     = Hash(salt + password(UTF-16LE))
 *      Hn     = Hash(u32le(i) + Hn-1)             (i = 0 .. spinCount-1)
 *      Hfinal = Hash(Hn + blockKey)
 *      key    = Hfinal の先頭 keyBits/8 バイト
 *  - パッケージ暗号: AES-256-CBC。4096 バイトごとのセグメントに分け、
 *    各セグメントの IV は Hash(keyDataSalt + u32le(segmentNo)) の先頭 16 バイト。
 *  - パスワード照合は verifierHashInput のハッシュと encryptedVerifierHashValue の
 *    比較で行い、不一致なら例外を投げる。dataIntegrity の HMAC も検証する。
 *
 * 外部依存なし (Node.js 標準の node:crypto のみ)。
 */
import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes, timingSafeEqual, } from 'node:crypto';
// ---------------------------------------------------------------------------
// 汎用ヘルパー
// ---------------------------------------------------------------------------
function u16le(v) {
    const b = Buffer.alloc(2);
    b.writeUInt16LE(v & 0xffff, 0);
    return b;
}
function u32le(v) {
    const b = Buffer.alloc(4);
    b.writeUInt32LE(v >>> 0, 0);
    return b;
}
function hashName(algorithm) {
    switch (algorithm.toUpperCase()) {
        case 'SHA1':
            return 'sha1';
        case 'SHA256':
            return 'sha256';
        case 'SHA384':
            return 'sha384';
        case 'SHA512':
            return 'sha512';
        case 'MD5':
            return 'md5';
        default:
            throw new Error(`encryption: unsupported hash algorithm: ${algorithm}`);
    }
}
function hashWith(algorithm, ...parts) {
    const h = createHash(hashName(algorithm));
    for (const p of parts)
        h.update(p);
    return h.digest();
}
function hashSize(algorithm) {
    return createHash(hashName(algorithm)).digest().length;
}
/**
 * 長さを n に揃える。長ければ切り詰め、短ければ 0x36 で埋める
 * (MS-OFFCRYPTO 2.3.4.11 の「短いハッシュは 0x36 でパディング」に従う)。
 */
function normalizeKey(buf, n) {
    if (buf.length >= n)
        return buf.subarray(0, n);
    const out = Buffer.alloc(n, 0x36);
    buf.copy(out);
    return out;
}
function cipherName(keyLength) {
    return keyLength === 16 ? 'aes-128-cbc' : keyLength === 24 ? 'aes-192-cbc' : 'aes-256-cbc';
}
/**
 * AES-CBC 暗号化。ECMA-376 Agile は PKCS#7 ではなく 0x00 パディングなので、
 * ブロック境界でないデータはゼロで埋めてから暗号化する。
 */
function aesEncrypt(key, iv, data) {
    const padded = data.length % 16 === 0
        ? data
        : Buffer.concat([data, Buffer.alloc(16 - (data.length % 16))]);
    const cipher = createCipheriv(cipherName(key.length), key, normalizeKey(iv, 16));
    cipher.setAutoPadding(false);
    return Buffer.concat([cipher.update(padded), cipher.final()]);
}
/** AES-CBC 復号 (パディング処理なし。呼び出し側が必要なら切り詰める)。 */
function aesDecrypt(key, iv, data) {
    const decipher = createDecipheriv(cipherName(key.length), key, normalizeKey(iv, 16));
    decipher.setAutoPadding(false);
    return Buffer.concat([decipher.update(data), decipher.final()]);
}
function passwordBytes(password) {
    return Buffer.from(password, 'utf16le');
}
// ---------------------------------------------------------------------------
// Agile 鍵導出
// ---------------------------------------------------------------------------
const BLOCK_KEY_VERIFIER_HASH_INPUT = Buffer.from([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
const BLOCK_KEY_VERIFIER_HASH_VALUE = Buffer.from([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
const BLOCK_KEY_ENCRYPTED_KEY_VALUE = Buffer.from([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);
const BLOCK_KEY_HMAC_KEY = Buffer.from([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]);
const BLOCK_KEY_HMAC_VALUE = Buffer.from([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]);
/**
 * Agile のパスワード鍵導出。
 * @param salt       鍵暗号化用 (keyEncryptor) の salt
 * @param blockKey   用途ごとの固定 8 バイト
 * @param keyBytes   鍵長 (バイト)
 */
function deriveKey(password, salt, spinCount, blockKey, keyBytes, hashAlgorithm = 'SHA512') {
    let h = hashWith(hashAlgorithm, salt, passwordBytes(password));
    const iterator = Buffer.alloc(4);
    for (let i = 0; i < spinCount; i++) {
        iterator.writeUInt32LE(i >>> 0, 0);
        h = hashWith(hashAlgorithm, iterator, h);
    }
    const final = hashWith(hashAlgorithm, h, blockKey);
    return normalizeKey(final, keyBytes);
}
/** ソルトから AES の IV を作る (blockSize に切り詰め / 0x36 でパディング)。 */
function ivFromSalt(salt, blockSize) {
    return normalizeKey(salt, blockSize);
}
/** Hash(salt + blockKey) を blockSize に切り詰めた IV (dataIntegrity 用)。 */
function ivFromBlockKey(salt, blockKey, blockSize, hashAlgorithm) {
    return normalizeKey(hashWith(hashAlgorithm, salt, blockKey), blockSize);
}
// ---------------------------------------------------------------------------
// EncryptionInfo XML
// ---------------------------------------------------------------------------
const XMLNS_ENCRYPTION = 'http://schemas.microsoft.com/office/2006/encryption';
const XMLNS_PASSWORD = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password';
const XMLNS_CERTIFICATE = 'http://schemas.microsoft.com/office/2006/keyEncryptor/certificate';
const KEY_ENCRYPTOR_URI = XMLNS_PASSWORD;
/** XML から `<tag ...>` の属性値を取り出す (名前空間プレフィックスは無視)。 */
function xmlAttr(xml, tag, name) {
    const tagRe = new RegExp(`<(?:[\\w.-]+:)?${tag}\\b([^>]*)>`, 'i');
    const m = tagRe.exec(xml);
    if (!m)
        return undefined;
    const attrRe = new RegExp(`\\b${name}\\s*=\\s*"([^"]*)"`, 'i');
    return attrRe.exec(m[1] ?? '')?.[1];
}
function requireAttr(xml, tag, name) {
    const value = xmlAttr(xml, tag, name);
    if (value === undefined)
        throw new Error(`encryption: <${tag}> is missing the ${name} attribute`);
    return value;
}
function attrNumber(xml, tag, name, fallback) {
    const raw = xmlAttr(xml, tag, name);
    if (raw === undefined) {
        if (fallback !== undefined)
            return fallback;
        throw new Error(`encryption: <${tag}> is missing the ${name} attribute`);
    }
    const n = Number(raw);
    if (!Number.isFinite(n))
        throw new Error(`encryption: ${name} is not a number: ${raw}`);
    return n;
}
function attrBase64(xml, tag, name) {
    return Buffer.from(requireAttr(xml, tag, name), 'base64');
}
function xmlEscape(value) {
    return value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}
// ---------------------------------------------------------------------------
// CFB (Compound File Binary) 書き込み
// ---------------------------------------------------------------------------
const CFB_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const SECTOR_SIZE = 512;
const MINI_SECTOR_SIZE = 64;
const MINI_CUTOFF = 4096;
const FREESECT = 0xffffffff;
const ENDOFCHAIN = 0xfffffffe;
const FATSECT = 0xfffffffd;
const NOSTREAM = 0xffffffff;
/** CFB の名前比較 (長さ → 大文字化した UTF-16)。 */
function compareCfbNames(a, b) {
    if (a.length !== b.length)
        return a.length - b.length;
    const ua = a.toUpperCase();
    const ub = b.toUpperCase();
    for (let i = 0; i < ua.length; i++) {
        const ca = ua.charCodeAt(i);
        const cb = ub.charCodeAt(i);
        if (ca !== cb)
            return ca - cb;
    }
    return 0;
}
/** ソート済みエントリ (1 始まりの番号) から釣り合った二分探索木を組む。 */
function buildDirTree(entries, ids) {
    if (ids.length === 0)
        return NOSTREAM;
    const mid = Math.floor(ids.length / 2);
    const id = ids[mid];
    const entry = entries[id - 1];
    entry.left = buildDirTree(entries, ids.slice(0, mid));
    entry.right = buildDirTree(entries, ids.slice(mid + 1));
    return id;
}
/** 複数ストリームから CFB コンテナを組み立てる。 */
function buildCfb(streams) {
    // --- ミニ / 通常ストリームの振り分けとミニストリーム・ミニ FAT ---
    const miniParts = [];
    const miniFat = [];
    const entries = [];
    for (const s of streams) {
        const isMini = s.data.length < MINI_CUTOFF;
        const entry = {
            name: s.name,
            data: s.data,
            isMini,
            start: ENDOFCHAIN,
            miniStart: ENDOFCHAIN,
            left: NOSTREAM,
            right: NOSTREAM,
            child: NOSTREAM,
        };
        if (isMini) {
            const count = Math.ceil(s.data.length / MINI_SECTOR_SIZE);
            if (count > 0) {
                entry.miniStart = miniFat.length;
                const base = miniFat.length;
                for (let j = 0; j < count; j++) {
                    miniFat.push(j === count - 1 ? ENDOFCHAIN : base + j + 1);
                }
                const padded = Buffer.alloc(count * MINI_SECTOR_SIZE);
                s.data.copy(padded);
                miniParts.push(padded);
            }
        }
        entries.push(entry);
    }
    const miniStream = Buffer.concat(miniParts);
    const miniStreamSectors = Math.ceil(miniStream.length / SECTOR_SIZE);
    const miniFatBytes = miniFat.length * 4;
    const miniFatSectors = Math.ceil(miniFatBytes / SECTOR_SIZE);
    // --- セクタ数の見積もり ---
    let bigStreamSectors = 0;
    for (const e of entries) {
        if (!e.isMini)
            bigStreamSectors += Math.ceil(e.data.length / SECTOR_SIZE);
    }
    const dirEntries = 1 + entries.length;
    const dirSectors = Math.ceil((dirEntries * 128) / SECTOR_SIZE);
    const dataSectors = miniStreamSectors + miniFatSectors + dirSectors + bigStreamSectors;
    let fatSectors = 1;
    while (dataSectors + fatSectors > fatSectors * 128)
        fatSectors++;
    if (fatSectors > 109)
        throw new Error('CFB: too many sectors for a single header DIFAT');
    const totalSectors = dataSectors + fatSectors;
    // --- セクタ番号の割り当て ---
    let next = fatSectors; // 0..fatSectors-1 は FAT 自身
    const dirStart = next;
    next += dirSectors;
    const miniFatStart = miniFatSectors > 0 ? next : ENDOFCHAIN;
    next += miniFatSectors;
    const miniStreamStart = miniStreamSectors > 0 ? next : ENDOFCHAIN;
    next += miniStreamSectors;
    for (const e of entries) {
        if (!e.isMini && e.data.length > 0) {
            e.start = next;
            next += Math.ceil(e.data.length / SECTOR_SIZE);
        }
    }
    // --- FAT ---
    const fat = new Array(fatSectors * 128).fill(FREESECT);
    for (let i = 0; i < fatSectors; i++)
        fat[i] = FATSECT;
    const chain = (start, count) => {
        if (start === ENDOFCHAIN || count === 0)
            return;
        for (let j = 0; j < count; j++) {
            fat[start + j] = j === count - 1 ? ENDOFCHAIN : start + j + 1;
        }
    };
    chain(dirStart, dirSectors);
    chain(miniFatStart, miniFatSectors);
    chain(miniStreamStart, miniStreamSectors);
    for (const e of entries) {
        if (!e.isMini && e.data.length > 0)
            chain(e.start, Math.ceil(e.data.length / SECTOR_SIZE));
    }
    // --- ディレクトリ (釣り合った二分探索木) ---
    const sortedIds = entries
        .map((_e, i) => i + 1)
        .sort((a, b) => compareCfbNames(entries[a - 1].name, entries[b - 1].name));
    const rootChild = buildDirTree(entries, sortedIds);
    const dir = Buffer.alloc(dirSectors * SECTOR_SIZE);
    const writeDirEntry = (index, name, type, left, right, child, start, size) => {
        const off = index * 128;
        const nameBuf = Buffer.from(name + '\0', 'utf16le');
        nameBuf.copy(dir, off);
        dir.writeUInt16LE(nameBuf.length, off + 64);
        dir.writeUInt8(type, off + 66);
        dir.writeUInt8(1, off + 67); // 黒 (全ノード黒の二分探索木は赤黒木として妥当)
        dir.writeUInt32LE(left, off + 68);
        dir.writeUInt32LE(right, off + 72);
        dir.writeUInt32LE(child, off + 76);
        dir.writeUInt32LE(start, off + 116);
        dir.writeUInt32LE(size >>> 0, off + 120);
        dir.writeUInt32LE(Math.floor(size / 0x100000000) >>> 0, off + 124);
    };
    writeDirEntry(0, 'Root Entry', 5, NOSTREAM, NOSTREAM, rootChild, miniStreamStart, miniStream.length);
    entries.forEach((e, i) => {
        writeDirEntry(i + 1, e.name, 2, e.left, e.right, e.child, e.isMini ? e.miniStart : e.start, e.data.length);
    });
    // --- セクタのバイト列 ---
    const fatBuf = Buffer.alloc(fatSectors * SECTOR_SIZE);
    for (let i = 0; i < fat.length; i++)
        fatBuf.writeUInt32LE(fat[i], i * 4);
    const miniFatBuf = Buffer.alloc(miniFatSectors * SECTOR_SIZE);
    for (let i = 0; i < miniFat.length; i++)
        miniFatBuf.writeUInt32LE(miniFat[i], i * 4);
    const miniStreamBuf = Buffer.alloc(miniStreamSectors * SECTOR_SIZE);
    miniStream.copy(miniStreamBuf);
    const sectors = [];
    sectors.push(fatBuf);
    sectors.push(dir);
    if (miniFatSectors > 0)
        sectors.push(miniFatBuf);
    if (miniStreamSectors > 0)
        sectors.push(miniStreamBuf);
    for (const e of entries) {
        if (!e.isMini && e.data.length > 0) {
            const padded = Buffer.alloc(Math.ceil(e.data.length / SECTOR_SIZE) * SECTOR_SIZE);
            e.data.copy(padded);
            sectors.push(padded);
        }
    }
    const body = Buffer.concat(sectors);
    if (body.length !== totalSectors * SECTOR_SIZE) {
        throw new Error('CFB: sector layout mismatch');
    }
    // --- ヘッダ ---
    const header = Buffer.alloc(SECTOR_SIZE);
    CFB_SIGNATURE.copy(header, 0);
    header.writeUInt16LE(0x003e, 24); // minor version
    header.writeUInt16LE(0x0003, 26); // major version (512-byte sectors)
    header.writeUInt16LE(0xfffe, 28); // byte order
    header.writeUInt16LE(9, 30); // sector shift
    header.writeUInt16LE(6, 32); // mini sector shift
    header.writeUInt32LE(0, 40); // directory sectors (v3 は 0)
    header.writeUInt32LE(fatSectors, 44);
    header.writeUInt32LE(dirStart, 48);
    header.writeUInt32LE(0, 52); // transaction signature
    header.writeUInt32LE(MINI_CUTOFF, 56);
    header.writeUInt32LE(miniFatStart, 60);
    header.writeUInt32LE(miniFatSectors, 64);
    header.writeUInt32LE(ENDOFCHAIN, 68); // DIFAT 開始 (なし)
    header.writeUInt32LE(0, 72); // DIFAT セクタ数
    for (let i = 0; i < 109; i++) {
        header.writeUInt32LE(i < fatSectors ? i : FREESECT, 76 + i * 4);
    }
    return Buffer.concat([header, body]);
}
/** CFB コンテナ内の全ストリーム (type 2) を名前で引ける形で返す。 */
export function readCfbStreams(buf) {
    if (buf.length < 512 || buf.subarray(0, 8).toString('hex') !== CFB_SIGNATURE.toString('hex')) {
        throw new Error('encryption: invalid CFB signature');
    }
    const sectorSize = 1 << buf.readUInt16LE(30);
    const miniSectorSize = 1 << buf.readUInt16LE(32);
    const numFatSectors = buf.readUInt32LE(44);
    const dirStart = buf.readUInt32LE(48);
    const miniCutoff = buf.readUInt32LE(56);
    const miniFatStart = buf.readUInt32LE(60);
    const numMiniFatSectors = buf.readUInt32LE(64);
    const difatStart = buf.readUInt32LE(68);
    const numDifatSectors = buf.readUInt32LE(72);
    const sector = (n) => {
        const off = sectorSize + n * sectorSize;
        if (off + sectorSize > buf.length)
            throw new Error('encryption: sector out of range');
        return buf.subarray(off, off + sectorSize);
    };
    // --- DIFAT: ヘッダ内 109 個 + DIFAT セクタの連鎖 ---
    const fatSectorIds = [];
    for (let i = 0; i < 109; i++) {
        const id = buf.readUInt32LE(76 + i * 4);
        if (id !== FREESECT && id !== ENDOFCHAIN)
            fatSectorIds.push(id);
    }
    let difat = difatStart;
    const perDifat = sectorSize / 4 - 1;
    for (let i = 0; i < numDifatSectors && difat !== ENDOFCHAIN && difat !== FREESECT; i++) {
        const sec = sector(difat);
        for (let j = 0; j < perDifat; j++) {
            const id = sec.readUInt32LE(j * 4);
            if (id !== FREESECT && id !== ENDOFCHAIN)
                fatSectorIds.push(id);
        }
        difat = sec.readUInt32LE(perDifat * 4);
    }
    if (fatSectorIds.length < numFatSectors) {
        throw new Error('encryption: not enough FAT sectors');
    }
    // --- FAT ---
    const fat = [];
    for (let i = 0; i < numFatSectors; i++) {
        const sec = sector(fatSectorIds[i]);
        for (let j = 0; j < sectorSize / 4; j++)
            fat.push(sec.readUInt32LE(j * 4));
    }
    const readChain = (start, limit) => {
        const parts = [];
        const seen = new Set();
        let cur = start;
        while (cur !== ENDOFCHAIN && cur !== FREESECT) {
            if (seen.has(cur))
                throw new Error('encryption: FAT chain is circular');
            if (cur >= fat.length)
                throw new Error('encryption: FAT chain out of range');
            seen.add(cur);
            parts.push(sector(cur));
            if (limit !== undefined && parts.length * sectorSize >= limit)
                break;
            cur = fat[cur];
        }
        const out = Buffer.concat(parts);
        return limit === undefined ? out : out.subarray(0, limit);
    };
    // --- ディレクトリ ---
    const dirData = readChain(dirStart);
    const entries = [];
    for (let off = 0; off + 128 <= dirData.length; off += 128) {
        const nameLen = dirData.readUInt16LE(off + 64);
        const type = dirData.readUInt8(off + 66);
        if (nameLen === 0 || type === 0) {
            entries.push({ name: '', type: 0, start: NOSTREAM, size: 0 });
            continue;
        }
        const name = dirData.subarray(off, off + Math.max(0, nameLen - 2)).toString('utf16le');
        const start = dirData.readUInt32LE(off + 116);
        const sizeLo = dirData.readUInt32LE(off + 120);
        // v3 (512 バイトセクタ) では上位 32 ビットは無視する
        const sizeHi = sectorSize >= 4096 ? dirData.readUInt32LE(off + 124) : 0;
        entries.push({ name, type, start, size: sizeLo + sizeHi * 0x100000000 });
    }
    const root = entries.find((e) => e.type === 5);
    if (!root)
        throw new Error('encryption: missing root directory');
    const miniStream = root.size > 0 && root.start !== ENDOFCHAIN ? readChain(root.start, root.size) : Buffer.alloc(0);
    let miniFat = null;
    const readStream = (target) => {
        if (target.size === 0)
            return Buffer.alloc(0);
        if (target.size < miniCutoff) {
            if (miniFat === null) {
                const miniFatData = readChain(miniFatStart, numMiniFatSectors * sectorSize);
                miniFat = [];
                for (let i = 0; i + 4 <= miniFatData.length; i += 4) {
                    miniFat.push(miniFatData.readUInt32LE(i));
                }
            }
            const parts = [];
            const seen = new Set();
            let cur = target.start;
            while (cur !== ENDOFCHAIN && cur !== FREESECT) {
                if (seen.has(cur))
                    throw new Error('encryption: mini FAT chain is circular');
                seen.add(cur);
                const off = cur * miniSectorSize;
                if (off + miniSectorSize > miniStream.length) {
                    throw new Error('encryption: mini stream out of range');
                }
                parts.push(miniStream.subarray(off, off + miniSectorSize));
                cur = miniFat[cur] ?? ENDOFCHAIN;
            }
            return Buffer.concat(parts).subarray(0, target.size);
        }
        return readChain(target.start, target.size);
    };
    const out = new Map();
    for (const e of entries) {
        if (e.type === 2)
            out.set(e.name, readStream(e));
    }
    return out;
}
// ---------------------------------------------------------------------------
// EncryptedPackage
// ---------------------------------------------------------------------------
const SEGMENT_SIZE = 4096;
function segmentIv(keyDataSalt, block, hashAlgorithm) {
    return hashWith(hashAlgorithm, keyDataSalt, u32le(block)).subarray(0, 16);
}
/** 平文を 4096 バイト単位で AES-CBC 暗号化し、8 バイトの長さヘッダを付ける。 */
function encryptPackage(plain, key, keyDataSalt, hashAlgorithm) {
    const header = Buffer.alloc(8);
    header.writeBigUInt64LE(BigInt(plain.length), 0);
    const parts = [header];
    for (let block = 0, pos = 0; pos < plain.length; block++, pos += SEGMENT_SIZE) {
        const segment = plain.subarray(pos, Math.min(pos + SEGMENT_SIZE, plain.length));
        const padded = Buffer.alloc(Math.ceil(segment.length / 16) * 16);
        segment.copy(padded);
        parts.push(aesEncrypt(key, segmentIv(keyDataSalt, block, hashAlgorithm), padded));
    }
    return Buffer.concat(parts);
}
/** EncryptedPackage を復号して平文を返す。 */
function decryptPackage(data, key, keyDataSalt, hashAlgorithm) {
    if (data.length < 8)
        throw new Error('encryption: EncryptedPackage too short');
    const total = Number(data.readBigUInt64LE(0));
    if (!Number.isSafeInteger(total) || total < 0) {
        throw new Error('encryption: invalid EncryptedPackage length');
    }
    const body = data.subarray(8);
    const out = Buffer.alloc(total);
    let written = 0;
    let offset = 0;
    for (let block = 0; written < total; block++) {
        const segmentLen = Math.min(SEGMENT_SIZE, total - written);
        const encryptedLen = Math.ceil(segmentLen / 16) * 16;
        if (offset + encryptedLen > body.length) {
            throw new Error('encryption: EncryptedPackage is truncated');
        }
        const decrypted = aesDecrypt(key, segmentIv(keyDataSalt, block, hashAlgorithm), body.subarray(offset, offset + encryptedLen));
        decrypted.copy(out, written, 0, segmentLen);
        written += segmentLen;
        offset += encryptedLen;
    }
    return out;
}
// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------
const AGILE_MAJOR = 4;
const AGILE_MINOR = 4;
const AGILE_FLAGS = 0x40;
const SPIN_COUNT = 100000;
const KEY_BITS = 256;
const HASH_ALGORITHM = 'SHA512';
/** CFB シグネチャ (暗号化された Office ファイル) かどうか。 */
export function isEncrypted(buf) {
    return buf.length >= 8 && buf.subarray(0, 8).equals(CFB_SIGNATURE);
}
/**
 * 平文の .xlsx をパスワードで暗号化する (ECMA-376 Agile Encryption)。
 * 戻り値は CFB コンテナのバイト列。
 */
export function encryptXlsx(plain, password) {
    const SALT_SIZE = 16;
    const BLOCK_SIZE = 16;
    const keyBytes = KEY_BITS / 8;
    const hashLen = hashSize(HASH_ALGORITHM);
    const keyDataSalt = randomBytes(SALT_SIZE);
    const keyEncryptorSalt = randomBytes(SALT_SIZE);
    // --- パッケージ鍵と暗号文 ---
    const packageKey = randomBytes(keyBytes);
    const encryptedPackage = encryptPackage(plain, packageKey, keyDataSalt, HASH_ALGORITHM);
    // --- verifier ---
    // verifierHashInput は saltSize バイト。verifierHashValue はハッシュをブロック境界まで埋める。
    const verifierHashInput = randomBytes(SALT_SIZE);
    const verifierHashValue = hashWith(HASH_ALGORITHM, verifierHashInput);
    const verifierInputKey = deriveKey(password, keyEncryptorSalt, SPIN_COUNT, BLOCK_KEY_VERIFIER_HASH_INPUT, keyBytes, HASH_ALGORITHM);
    const verifierValueKey = deriveKey(password, keyEncryptorSalt, SPIN_COUNT, BLOCK_KEY_VERIFIER_HASH_VALUE, keyBytes, HASH_ALGORITHM);
    const keyEncryptorIv = ivFromSalt(keyEncryptorSalt, BLOCK_SIZE);
    const encryptedVerifierHashInput = aesEncrypt(verifierInputKey, keyEncryptorIv, verifierHashInput);
    const encryptedVerifierHashValue = aesEncrypt(verifierValueKey, keyEncryptorIv, verifierHashValue);
    // --- パッケージ鍵の暗号化 ---
    const packageKeyKey = deriveKey(password, keyEncryptorSalt, SPIN_COUNT, BLOCK_KEY_ENCRYPTED_KEY_VALUE, keyBytes, HASH_ALGORITHM);
    const encryptedKeyValue = aesEncrypt(packageKeyKey, keyEncryptorIv, packageKey);
    // --- dataIntegrity (HMAC) ---
    // HMAC 鍵/値はパッケージ鍵で暗号化し、IV は Hash(keyDataSalt + blockKey)。
    const hmacKey = randomBytes(hashLen);
    const hmacValue = createHmac(hashName(HASH_ALGORITHM), hmacKey).update(encryptedPackage).digest();
    const hmacKeyIv = ivFromBlockKey(keyDataSalt, BLOCK_KEY_HMAC_KEY, BLOCK_SIZE, HASH_ALGORITHM);
    const hmacValueIv = ivFromBlockKey(keyDataSalt, BLOCK_KEY_HMAC_VALUE, BLOCK_SIZE, HASH_ALGORITHM);
    const encryptedHmacKey = aesEncrypt(packageKey, hmacKeyIv, hmacKey);
    const encryptedHmacValue = aesEncrypt(packageKey, hmacValueIv, hmacValue);
    const b64 = (b) => b.toString('base64');
    const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
        `<encryption xmlns="${XMLNS_ENCRYPTION}" xmlns:p="${XMLNS_PASSWORD}" xmlns:c="${XMLNS_CERTIFICATE}">` +
        `<keyData saltSize="${SALT_SIZE}" blockSize="${BLOCK_SIZE}" keyBits="${KEY_BITS}" hashSize="${hashLen}" ` +
        'cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" ' +
        `saltValue="${b64(keyDataSalt)}"/>` +
        `<dataIntegrity encryptedHmacKey="${b64(encryptedHmacKey)}" encryptedHmacValue="${b64(encryptedHmacValue)}"/>` +
        '<keyEncryptors>' +
        `<keyEncryptor uri="${xmlEscape(KEY_ENCRYPTOR_URI)}">` +
        `<p:encryptedKey spinCount="${SPIN_COUNT}" saltSize="${SALT_SIZE}" blockSize="${BLOCK_SIZE}" keyBits="${KEY_BITS}" hashSize="${hashLen}" ` +
        'cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" ' +
        `saltValue="${b64(keyEncryptorSalt)}" ` +
        `encryptedVerifierHashInput="${b64(encryptedVerifierHashInput)}" ` +
        `encryptedVerifierHashValue="${b64(encryptedVerifierHashValue)}" ` +
        `encryptedKeyValue="${b64(encryptedKeyValue)}"/>` +
        '</keyEncryptor>' +
        '</keyEncryptors>' +
        '</encryption>';
    const infoHeader = Buffer.concat([u16le(AGILE_MAJOR), u16le(AGILE_MINOR), u32le(AGILE_FLAGS)]);
    const encryptionInfo = Buffer.concat([infoHeader, Buffer.from(xml, 'utf8')]);
    return buildCfb([
        { name: 'EncryptionInfo', data: encryptionInfo },
        { name: 'EncryptedPackage', data: encryptedPackage },
    ]);
}
/**
 * 暗号化された .xlsx をパスワードで復号する。
 * パスワードが違う場合や改ざんされている場合は例外を投げる。
 */
export function decryptXlsx(encrypted, password) {
    if (!isEncrypted(encrypted)) {
        throw new Error('encryption: not an encrypted Office file (CFB)');
    }
    const streams = readCfbStreams(encrypted);
    const info = streams.get('EncryptionInfo');
    const packageData = streams.get('EncryptedPackage');
    if (!info)
        throw new Error('encryption: missing EncryptionInfo stream');
    if (!packageData)
        throw new Error('encryption: missing EncryptedPackage stream');
    if (info.length < 8)
        throw new Error('encryption: EncryptionInfo too short');
    const major = info.readUInt16LE(0);
    const minor = info.readUInt16LE(2);
    const flags = info.readUInt32LE(4);
    if (major !== AGILE_MAJOR || minor !== AGILE_MINOR || (flags & AGILE_FLAGS) === 0) {
        throw new Error(`encryption: unsupported encryption scheme (version ${major}.${minor}, flags 0x${flags.toString(16)})`);
    }
    const xml = info.subarray(8).toString('utf8');
    // keyData はパッケージ暗号と HMAC 用、encryptedKey はパスワード鍵導出用。
    const keyDataHash = xmlAttr(xml, 'keyData', 'hashAlgorithm') ?? HASH_ALGORITHM;
    const keyDataBlockSize = attrNumber(xml, 'keyData', 'blockSize', 16);
    const keyDataHashSize = attrNumber(xml, 'keyData', 'hashSize', hashSize(keyDataHash));
    const keyDataSalt = attrBase64(xml, 'keyData', 'saltValue');
    const keyEncryptorHash = xmlAttr(xml, 'encryptedKey', 'hashAlgorithm') ?? keyDataHash;
    const keyEncryptorBlockSize = attrNumber(xml, 'encryptedKey', 'blockSize', 16);
    const keyBytes = attrNumber(xml, 'encryptedKey', 'keyBits', KEY_BITS) / 8;
    const spinCount = attrNumber(xml, 'encryptedKey', 'spinCount', SPIN_COUNT);
    const keyEncryptorSalt = attrBase64(xml, 'encryptedKey', 'saltValue');
    const encryptedVerifierHashInput = attrBase64(xml, 'encryptedKey', 'encryptedVerifierHashInput');
    const encryptedVerifierHashValue = attrBase64(xml, 'encryptedKey', 'encryptedVerifierHashValue');
    const encryptedKeyValue = attrBase64(xml, 'encryptedKey', 'encryptedKeyValue');
    // --- verifier の検証 (パスワード照合) ---
    const keyEncryptorIv = ivFromSalt(keyEncryptorSalt, keyEncryptorBlockSize);
    const verifierInputKey = deriveKey(password, keyEncryptorSalt, spinCount, BLOCK_KEY_VERIFIER_HASH_INPUT, keyBytes, keyEncryptorHash);
    const verifierValueKey = deriveKey(password, keyEncryptorSalt, spinCount, BLOCK_KEY_VERIFIER_HASH_VALUE, keyBytes, keyEncryptorHash);
    const verifierHashInput = aesDecrypt(verifierInputKey, keyEncryptorIv, encryptedVerifierHashInput);
    const verifierHashValue = aesDecrypt(verifierValueKey, keyEncryptorIv, encryptedVerifierHashValue);
    const expectedHash = hashWith(keyEncryptorHash, verifierHashInput);
    // verifierHashValue はブロック境界まで埋められているので hashSize に切り詰めて比較する。
    const storedHash = verifierHashValue.subarray(0, expectedHash.length);
    const hashOk = storedHash.length === expectedHash.length && timingSafeEqual(expectedHash, storedHash);
    if (!hashOk) {
        throw new Error('encryption: wrong password (or corrupted file)');
    }
    // --- パッケージ鍵 ---
    const packageKeyKey = deriveKey(password, keyEncryptorSalt, spinCount, BLOCK_KEY_ENCRYPTED_KEY_VALUE, keyBytes, keyEncryptorHash);
    const packageKey = aesDecrypt(packageKeyKey, keyEncryptorIv, encryptedKeyValue);
    // --- dataIntegrity (HMAC) の検証 ---
    // HMAC 鍵/値はパッケージ鍵で暗号化され、IV は Hash(keyDataSalt + blockKey)。
    const encryptedHmacKey = xmlAttr(xml, 'dataIntegrity', 'encryptedHmacKey');
    const encryptedHmacValue = xmlAttr(xml, 'dataIntegrity', 'encryptedHmacValue');
    if (encryptedHmacKey && encryptedHmacValue) {
        const hmacKeyIv = ivFromBlockKey(keyDataSalt, BLOCK_KEY_HMAC_KEY, keyDataBlockSize, keyDataHash);
        const hmacValueIv = ivFromBlockKey(keyDataSalt, BLOCK_KEY_HMAC_VALUE, keyDataBlockSize, keyDataHash);
        const hmacKey = aesDecrypt(packageKey, hmacKeyIv, Buffer.from(encryptedHmacKey, 'base64')).subarray(0, keyDataHashSize);
        const hmacValue = aesDecrypt(packageKey, hmacValueIv, Buffer.from(encryptedHmacValue, 'base64')).subarray(0, keyDataHashSize);
        const actual = createHmac(hashName(keyDataHash), hmacKey).update(packageData).digest();
        const hmacOk = actual.length === hmacValue.length && timingSafeEqual(actual, hmacValue);
        if (!hmacOk) {
            throw new Error('encryption: data integrity check failed (wrong password or tampering)');
        }
    }
    return decryptPackage(packageData, packageKey, keyDataSalt, keyDataHash);
}
