/**
 * .xlsx (OOXML / OPC) のデジタル署名 (XMLDSig)。
 *
 * 追加するパーツ:
 * - _xmlsignatures/origin.sigs             … 署名の起点 (署名パーツへの関係)
 * - _xmlsignatures/_rels/origin.sigs.rels  … origin.sigs の関係
 * - _xmlsignatures/sig1.xml                … XMLDSig の Signature
 *
 * [Content_Types].xml に Override を追加し、_rels/.rels から origin.sigs へ
 * 関係を張る (Excel が署名済みパッケージとして認識するための配置)。
 *
 * Signature は SignedInfo を簡易 C14N で正規化し、RSA-SHA256 で署名する。
 * Reference は sig1.xml 以外の全パーツ (origin.sigs を含む) を 1 つずつ指し、
 * それぞれの DigestValue は SHA256 (base64) を入れる。
 *
 * 完全な Excel 準拠ではない (証明書チェーンや C14N の厳密実装はしない) が、
 * 生成した署名を自前で検証でき、改ざんを検出できることを目標にしている。
 *
 * 外部依存なし。
 */
import { createHash, createPrivateKey, createSign, createVerify } from 'node:crypto';
import { crc32, deflateRawSync } from 'node:zlib';
import { parseXml, readZip } from './xlsx.js';
// ---------------------------------------------------------------------------
// 定数
// ---------------------------------------------------------------------------
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const DSIG_NS = 'http://www.w3.org/2000/09/xmldsig#';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const C14N_ALG = 'http://www.w3.org/TR/2001/REC-xml-c14n-20010315';
const RSA_SHA256_ALG = 'http://www.w3.org/2001/04/xmldsig-more#rsa-sha256';
const SHA256_ALG = 'http://www.w3.org/2001/04/xmlenc#sha256';
const SIG_REL_TYPE = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/xml-signature';
const ORIGIN_REL_TYPE = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin';
const ORIGIN_CONTENT_TYPE = 'application/vnd.openxmlformats-package.digital-signature-origin';
const SIG_CONTENT_TYPE = 'application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml';
const SIG_PART = '_xmlsignatures/sig1.xml';
const ORIGIN_PART = '_xmlsignatures/origin.sigs';
const ORIGIN_RELS_PART = '_xmlsignatures/_rels/origin.sigs.rels';
// ---------------------------------------------------------------------------
// XML エスケープ
// ---------------------------------------------------------------------------
/** 通常の XML テキスト用エスケープ。 */
function escapeXmlText(value) {
    return value.replace(/[&<>]/g, (ch) => {
        switch (ch) {
            case '&': return '&amp;';
            case '<': return '&lt;';
            default: return '&gt;';
        }
    });
}
/** 属性値用エスケープ (生成 XML を書くとき)。 */
function escapeXmlAttr(value) {
    return value.replace(/[&<>"\t\n\r]/g, (ch) => {
        switch (ch) {
            case '&': return '&amp;';
            case '<': return '&lt;';
            case '>': return '&gt;';
            case '"': return '&quot;';
            case '\t': return '&#x9;';
            case '\n': return '&#xA;';
            default: return '&#xD;';
        }
    });
}
// ---------------------------------------------------------------------------
// 簡易 C14N
// ---------------------------------------------------------------------------
/** C14N のテキストノード (改行は正規化済みなので CR だけ文字参照にする)。 */
function canonicalText(value) {
    return value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/\r/g, '&#xD;');
}
/** C14N の属性値。 */
function canonicalAttr(value) {
    return value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/"/g, '&quot;')
        .replace(/\t/g, '&#x9;')
        .replace(/\n/g, '&#xA;')
        .replace(/\r/g, '&#xD;');
}
function namespacePrefix(attrName) {
    if (attrName === 'xmlns')
        return '';
    return attrName.slice('xmlns:'.length);
}
/**
 * 要素を正規化する (簡易 C14N)。
 *
 * - 名前空間宣言を先に、プレフィックス順で出す
 * - 通常の属性は名前順
 * - 空要素も開始/終了タグに分ける
 * - コメント・処理命令は扱わない (パーサが既に捨てている)
 */
function canonicalize(node) {
    if (typeof node === 'string')
        return canonicalText(node);
    const nsAttrs = [];
    const plainAttrs = [];
    for (const [name, value] of Object.entries(node.attrs)) {
        if (name === 'xmlns' || name.startsWith('xmlns:'))
            nsAttrs.push([name, value]);
        else
            plainAttrs.push([name, value]);
    }
    nsAttrs.sort((a, b) => namespacePrefix(a[0]).localeCompare(namespacePrefix(b[0])));
    plainAttrs.sort((a, b) => a[0].localeCompare(b[0]));
    let out = `<${node.name}`;
    for (const [name, value] of nsAttrs)
        out += ` ${name}="${canonicalAttr(value)}"`;
    for (const [name, value] of plainAttrs)
        out += ` ${name}="${canonicalAttr(value)}"`;
    out += '>';
    for (const child of node.children)
        out += canonicalize(child);
    out += `</${node.name}>`;
    return out;
}
// ---------------------------------------------------------------------------
// XML ツリーの操作
// ---------------------------------------------------------------------------
function childElements(el, name) {
    const out = [];
    for (const child of el.children) {
        if (typeof child !== 'string' && child.name === name)
            out.push(child);
    }
    return out;
}
function firstChild(el, name) {
    return childElements(el, name)[0];
}
function textContent(el) {
    let out = '';
    for (const child of el.children)
        out += typeof child === 'string' ? child : textContent(child);
    return out;
}
// ---------------------------------------------------------------------------
// パーツ名 / URI
// ---------------------------------------------------------------------------
/** "xl/worksheets/sheet 1.xml" -> "xl/worksheets/sheet%201.xml" (セグメント単位)。 */
function encodePartName(name) {
    return name.split('/').map((segment) => encodeURIComponent(segment)).join('/');
}
/** Reference URI -> ZIP 内のパーツ名。 */
function decodePartUri(uri) {
    const path = uri.startsWith('/') ? uri.slice(1) : uri;
    return path
        .split('/')
        .map((segment) => {
        try {
            return decodeURIComponent(segment);
        }
        catch {
            return segment;
        }
    })
        .join('/');
}
// ---------------------------------------------------------------------------
// ハッシュ / 署名
// ---------------------------------------------------------------------------
function sha256Base64(data) {
    return createHash('sha256').update(data).digest('base64');
}
/** PEM からヘッダ/フッタと空白を除いた base64 本体。 */
function pemBody(pem) {
    return pem
        .replace(/-----BEGIN [^-]+-----/g, '')
        .replace(/-----END [^-]+-----/g, '')
        .replace(/\s+/g, '');
}
/** SignedInfo を組み立てる (要素間に空白を入れない)。 */
function buildSignedInfo(parts) {
    const references = parts
        .map((part) => `<Reference URI="/${escapeXmlAttr(encodePartName(part.name))}">` +
        `<DigestMethod Algorithm="${SHA256_ALG}"/>` +
        `<DigestValue>${part.digest}</DigestValue>` +
        `</Reference>`)
        .join('');
    return (`<SignedInfo xmlns="${DSIG_NS}">` +
        `<CanonicalizationMethod Algorithm="${C14N_ALG}"/>` +
        `<SignatureMethod Algorithm="${RSA_SHA256_ALG}"/>` +
        references +
        `</SignedInfo>`);
}
// ---------------------------------------------------------------------------
// 署名対象パッケージの XML
// ---------------------------------------------------------------------------
function originSigsXml() {
    return (`${XML_DECL}` +
        `<Relationships xmlns="${PKG_REL_NS}">` +
        `<Relationship Id="idSig1" Type="${SIG_REL_TYPE}" Target="sig1.xml"/>` +
        `</Relationships>`);
}
function originSigsRelsXml() {
    return (`${XML_DECL}` +
        `<Relationships xmlns="${PKG_REL_NS}">` +
        `<Relationship Id="rId1" Type="${SIG_REL_TYPE}" Target="sig1.xml"/>` +
        `</Relationships>`);
}
/** [Content_Types].xml に署名パーツの Override を追加する。 */
function updateContentTypes(xml) {
    // 既存の署名関連 Override は取り除いてから付け直す (再署名で重複しない)。
    let out = xml.replace(/<Override\b[^>]*PartName="\/_xmlsignatures\/[^"]*"[^>]*\/>/g, '');
    const overrides = `<Override PartName="/${ORIGIN_PART}" ContentType="${ORIGIN_CONTENT_TYPE}"/>` +
        `<Override PartName="/${SIG_PART}" ContentType="${SIG_CONTENT_TYPE}"/>`;
    const close = out.lastIndexOf('</Types>');
    if (close < 0)
        throw new Error('signature: missing </Types> in [Content_Types].xml');
    out = out.slice(0, close) + overrides + out.slice(close);
    return out;
}
/** _rels/.rels から署名の起点へ関係を追加する。 */
function updateRootRels(xml) {
    if (xml.includes(`Target="${ORIGIN_PART}"`))
        return xml;
    const rel = `<Relationship Id="rIdSignatureOrigin" Type="${ORIGIN_REL_TYPE}" ` +
        `Target="${ORIGIN_PART}"/>`;
    const close = xml.lastIndexOf('</Relationships>');
    if (close < 0)
        throw new Error('signature: missing </Relationships> in _rels/.rels');
    return xml.slice(0, close) + rel + xml.slice(close);
}
const DOS_TIME = 0;
const DOS_DATE = 0x21; // 1980-01-01
/** パーツ列から ZIP を組み立てる (deflate、UTF-8 名、データディスクリプタなし)。 */
function buildZip(parts) {
    const localChunks = [];
    const centralChunks = [];
    let offset = 0;
    for (const part of parts) {
        const nameBuf = Buffer.from(part.name, 'utf8');
        const compressed = deflateRawSync(part.data);
        const crc = crc32(part.data) >>> 0;
        const local = Buffer.alloc(30);
        local.writeUInt32LE(0x04034b50, 0);
        local.writeUInt16LE(20, 4); // version needed
        local.writeUInt16LE(0x0800, 6); // UTF-8 フラグ
        local.writeUInt16LE(8, 8); // deflate
        local.writeUInt16LE(DOS_TIME, 10);
        local.writeUInt16LE(DOS_DATE, 12);
        local.writeUInt32LE(crc, 14);
        local.writeUInt32LE(compressed.length, 18);
        local.writeUInt32LE(part.data.length, 22);
        local.writeUInt16LE(nameBuf.length, 26);
        local.writeUInt16LE(0, 28); // extra length
        const central = Buffer.alloc(46);
        central.writeUInt32LE(0x02014b50, 0);
        central.writeUInt16LE(20, 4); // version made by
        central.writeUInt16LE(20, 6); // version needed
        central.writeUInt16LE(0x0800, 8);
        central.writeUInt16LE(8, 10);
        central.writeUInt16LE(DOS_TIME, 12);
        central.writeUInt16LE(DOS_DATE, 14);
        central.writeUInt32LE(crc, 16);
        central.writeUInt32LE(compressed.length, 20);
        central.writeUInt32LE(part.data.length, 24);
        central.writeUInt16LE(nameBuf.length, 28);
        central.writeUInt16LE(0, 30); // extra
        central.writeUInt16LE(0, 32); // comment
        central.writeUInt16LE(0, 34); // disk number
        central.writeUInt16LE(0, 36); // internal attrs
        central.writeUInt32LE(0, 38); // external attrs
        central.writeUInt32LE(offset, 42);
        localChunks.push(local, nameBuf, compressed);
        centralChunks.push(central, nameBuf);
        offset += 30 + nameBuf.length + compressed.length;
    }
    const centralBuf = Buffer.concat(centralChunks);
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(0, 4);
    eocd.writeUInt16LE(0, 6);
    eocd.writeUInt16LE(parts.length, 8);
    eocd.writeUInt16LE(parts.length, 10);
    eocd.writeUInt32LE(centralBuf.length, 12);
    eocd.writeUInt32LE(offset, 16);
    eocd.writeUInt16LE(0, 20);
    return Buffer.concat([...localChunks, centralBuf, eocd]);
}
// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------
/**
 * .xlsx に XMLDSig 署名を付けた新しいバッファを返す。
 *
 * @param buffer      元の .xlsx (ZIP)
 * @param privateKeyPem RSA 秘密鍵 (PKCS#1 / PKCS#8 PEM)
 * @param certPem     署名者の X.509 証明書 (PEM)。KeyInfo に埋め込む。
 */
export function signXlsx(buffer, privateKeyPem, certPem) {
    const original = readZip(buffer);
    const parts = new Map(original);
    // 既存の署名パーツは捨てる (再署名を冪等にする)。
    for (const name of [...parts.keys()]) {
        if (name.startsWith('_xmlsignatures/'))
            parts.delete(name);
    }
    const contentTypes = parts.get('[Content_Types].xml');
    if (!contentTypes)
        throw new Error('signature: missing [Content_Types].xml');
    parts.set('[Content_Types].xml', Buffer.from(updateContentTypes(contentTypes.toString('utf8')), 'utf8'));
    const rootRels = parts.get('_rels/.rels');
    const rootRelsXml = rootRels
        ? rootRels.toString('utf8')
        : `${XML_DECL}<Relationships xmlns="${PKG_REL_NS}"></Relationships>`;
    parts.set('_rels/.rels', Buffer.from(updateRootRels(rootRelsXml), 'utf8'));
    parts.set(ORIGIN_RELS_PART, Buffer.from(originSigsRelsXml(), 'utf8'));
    parts.set(ORIGIN_PART, Buffer.from(originSigsXml(), 'utf8'));
    // sig1.xml 以外の全パーツをダイジェスト化する。
    const digests = [...parts.entries()]
        .map(([name, data]) => ({ name, digest: sha256Base64(data) }))
        .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
    const signedInfo = buildSignedInfo(digests);
    // SignedInfo を正規化して RSA-SHA256 で署名する。
    const signedInfoElement = parseXml(signedInfo);
    const canonicalSignedInfo = canonicalize(signedInfoElement);
    const key = createPrivateKey(privateKeyPem);
    const signatureValue = createSign('RSA-SHA256')
        .update(canonicalSignedInfo, 'utf8')
        .sign(key)
        .toString('base64');
    const sigXml = `${XML_DECL}` +
        `<Signature xmlns="${DSIG_NS}">` +
        signedInfo +
        `<SignatureValue>${signatureValue}</SignatureValue>` +
        `<KeyInfo><X509Data><X509Certificate>${pemBody(certPem)}</X509Certificate></X509Data></KeyInfo>` +
        `</Signature>`;
    parts.set(SIG_PART, Buffer.from(sigXml, 'utf8'));
    return buildZip([...parts.entries()].map(([name, data]) => ({ name, data })));
}
/**
 * signXlsx が付けた署名を検証する。
 *
 * - SignatureValue を SignedInfo の正規化結果に対して RSA-SHA256 で検証
 * - 各 Reference の DigestValue とパーツの SHA256 を照合
 * - sig1.xml 以外の全パーツが Reference されていることも確認 (追加パーツ検出)
 */
export function verifyXlsxSignature(buffer, publicKeyPem) {
    try {
        const zip = readZip(buffer);
        const sigBuf = zip.get(SIG_PART);
        if (!sigBuf)
            return false;
        const signature = parseXml(sigBuf.toString('utf8'));
        if (signature.name !== 'Signature')
            return false;
        const signedInfo = firstChild(signature, 'SignedInfo');
        if (!signedInfo)
            return false;
        const signatureMethod = firstChild(signedInfo, 'SignatureMethod');
        if (!signatureMethod || signatureMethod.attrs.Algorithm !== RSA_SHA256_ALG)
            return false;
        const canonicalizationMethod = firstChild(signedInfo, 'CanonicalizationMethod');
        if (!canonicalizationMethod || canonicalizationMethod.attrs.Algorithm !== C14N_ALG) {
            return false;
        }
        const signatureValueEl = firstChild(signature, 'SignatureValue');
        if (!signatureValueEl)
            return false;
        const signatureValue = Buffer.from(textContent(signatureValueEl).trim(), 'base64');
        if (signatureValue.length === 0)
            return false;
        const canonicalSignedInfo = canonicalize(signedInfo);
        const valid = createVerify('RSA-SHA256')
            .update(canonicalSignedInfo, 'utf8')
            .verify(publicKeyPem, signatureValue);
        if (!valid)
            return false;
        // origin.sigs は必ず署名対象に含める。
        const referenced = new Set();
        let hasOrigin = false;
        for (const reference of childElements(signedInfo, 'Reference')) {
            const uri = reference.attrs.URI;
            if (uri === undefined)
                return false;
            const name = decodePartUri(uri);
            if (name === SIG_PART)
                return false; // 署名自身は参照できない
            if (referenced.has(name))
                return false;
            referenced.add(name);
            if (name === ORIGIN_PART)
                hasOrigin = true;
            const digestMethod = firstChild(reference, 'DigestMethod');
            if (!digestMethod || digestMethod.attrs.Algorithm !== SHA256_ALG)
                return false;
            const digestValueEl = firstChild(reference, 'DigestValue');
            if (!digestValueEl)
                return false;
            const expected = textContent(digestValueEl).trim();
            const data = zip.get(name);
            if (!data)
                return false;
            if (sha256Base64(data) !== expected)
                return false;
        }
        if (!hasOrigin)
            return false;
        if (!zip.has(ORIGIN_PART))
            return false;
        // 署名以外の全パーツが参照されていること (余分なパーツの混入を検出)。
        const expectedNames = new Set([...zip.keys()].filter((name) => name !== SIG_PART));
        if (expectedNames.size !== referenced.size)
            return false;
        for (const name of expectedNames) {
            if (!referenced.has(name))
                return false;
        }
        return true;
    }
    catch {
        return false;
    }
}
