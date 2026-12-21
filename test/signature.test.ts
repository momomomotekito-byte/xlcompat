/**
 * src/signature.ts のテスト。
 *
 * - 署名パーツの追加とパッケージ構造
 * - 自前検証 (verifyXlsxSignature) が true になる
 * - 未署名 / 別鍵 / パーツ改ざん / パーツ追加 / ZIP 破損 は false
 * - 再署名が冪等で、元のパーツが失われない
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash, generateKeyPairSync } from 'node:crypto';
import { crc32, deflateRawSync } from 'node:zlib';
import { Workbook } from '../src/workbook.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';
import { parseXml, readZip } from '../src/xlsx.ts';
import { signXlsx, verifyXlsxSignature } from '../src/signature.ts';

// ---------------------------------------------------------------------------
// テスト用の鍵と証明書
// ---------------------------------------------------------------------------

const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
const PRIVATE_PEM = privateKey.export({ type: 'pkcs8', format: 'pem' }).toString();
const PUBLIC_PEM = publicKey.export({ type: 'spki', format: 'pem' }).toString();
const OTHER_PUBLIC_PEM = generateKeyPairSync('rsa', { modulusLength: 2048 })
  .publicKey.export({ type: 'spki', format: 'pem' })
  .toString();

const CERT_BODY = Buffer.from('xlcompat test certificate').toString('base64');
const CERT_PEM =
  '-----BEGIN CERTIFICATE-----\n' + CERT_BODY + '\n-----END CERTIFICATE-----\n';

// ---------------------------------------------------------------------------
// ヘルパ
// ---------------------------------------------------------------------------

function makeXlsx(): Buffer {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 1);
  sheet.set('A2', '=A1+1');
  sheet.set('B1', 'こんにちは & <world>');
  return writeXlsxBuffer(workbook);
}

/** パーツ集合を書き換えて ZIP を組み直す (テスト用の最小ライター)。 */
function rewriteZip(src: Buffer, mutate: (parts: Map<string, Buffer>) => void): Buffer {
  const parts = new Map<string, Buffer>();
  for (const [name, data] of readZip(src)) parts.set(name, data);
  mutate(parts);

  const localChunks: Buffer[] = [];
  const centralChunks: Buffer[] = [];
  let offset = 0;
  for (const [name, data] of parts) {
    const nameBuf = Buffer.from(name, 'utf8');
    const compressed = deflateRawSync(data);
    const crc = crc32(data) >>> 0;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(compressed.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(8, 10);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(compressed.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);

    localChunks.push(local, nameBuf, compressed);
    centralChunks.push(central, nameBuf);
    offset += 30 + nameBuf.length + compressed.length;
  }

  const centralBuf = Buffer.concat(centralChunks);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(parts.size, 8);
  eocd.writeUInt16LE(parts.size, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);

  return Buffer.concat([...localChunks, centralBuf, eocd]);
}

function findElements(root: ReturnType<typeof parseXml>, name: string): ReturnType<typeof parseXml>[] {
  const out: ReturnType<typeof parseXml>[] = [];
  for (const child of root.children) {
    if (typeof child === 'string') continue;
    if (child.name === name) out.push(child);
    out.push(...findElements(child, name));
  }
  return out;
}

function textOf(el: ReturnType<typeof parseXml>): string {
  let out = '';
  for (const child of el.children) out += typeof child === 'string' ? child : textOf(child);
  return out;
}

const SOURCE = makeXlsx();
const SIGNED = signXlsx(SOURCE, PRIVATE_PEM, CERT_PEM);

// ---------------------------------------------------------------------------
// パッケージ構造
// ---------------------------------------------------------------------------

test('署名パーツ (_xmlsignatures) が 3 つ追加される', () => {
  const before = new Set(readZip(SOURCE).keys());
  const after = readZip(SIGNED);

  const added = [...after.keys()].filter((name) => !before.has(name)).sort();
  assert.deepEqual(added, [
    '_xmlsignatures/_rels/origin.sigs.rels',
    '_xmlsignatures/origin.sigs',
    '_xmlsignatures/sig1.xml',
  ]);

  // 元のパーツはすべて残っている
  for (const name of before) assert.ok(after.has(name), `missing ${name}`);
});

test('[Content_Types].xml に署名パーツの Override が入る', () => {
  const xml = readZip(SIGNED).get('[Content_Types].xml')!.toString('utf8');
  assert.ok(xml.includes('/_xmlsignatures/origin.sigs'));
  assert.ok(xml.includes('application/vnd.openxmlformats-package.digital-signature-origin'));
  assert.ok(xml.includes('/_xmlsignatures/sig1.xml'));
  assert.ok(
    xml.includes('application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml'),
  );

  // 再署名しても重複しない
  const resigned = signXlsx(SIGNED, PRIVATE_PEM, CERT_PEM);
  const resignedXml = readZip(resigned).get('[Content_Types].xml')!.toString('utf8');
  assert.equal(resignedXml.match(/_xmlsignatures\/origin\.sigs/g)?.length, 1);
  assert.equal(resignedXml.match(/_xmlsignatures\/sig1\.xml/g)?.length, 1);
});

test('_rels/.rels から origin.sigs へ関係が張られる', () => {
  const xml = readZip(SIGNED).get('_rels/.rels')!.toString('utf8');
  assert.ok(xml.includes('Target="_xmlsignatures/origin.sigs"'));
  assert.ok(xml.includes('digital-signature/origin'));
});

test('sig1.xml は SignedInfo / Reference / KeyInfo を持つ', () => {
  const xml = readZip(SIGNED).get('_xmlsignatures/sig1.xml')!.toString('utf8');
  const root = parseXml(xml);
  assert.equal(root.name, 'Signature');

  const signedInfo = findElements(root, 'SignedInfo')[0];
  assert.ok(signedInfo, 'SignedInfo がある');

  const signatureMethod = findElements(signedInfo, 'SignatureMethod')[0]!;
  assert.equal(signatureMethod.attrs.Algorithm, 'http://www.w3.org/2001/04/xmldsig-more#rsa-sha256');

  const references = findElements(signedInfo, 'Reference');
  const uris = references.map((ref) => ref.attrs.URI);
  assert.ok(uris.includes('/_xmlsignatures/origin.sigs'));
  assert.ok(uris.includes('/xl/workbook.xml'));
  assert.ok(!uris.some((uri) => uri === '/_xmlsignatures/sig1.xml'));

  // origin.sigs の DigestValue は実際の SHA256 と一致する
  const origin = readZip(SIGNED).get('_xmlsignatures/origin.sigs')!;
  const expected = createHash('sha256').update(origin).digest('base64');
  const originRef = references.find((ref) => ref.attrs.URI === '/_xmlsignatures/origin.sigs')!;
  assert.equal(textOf(findElements(originRef, 'DigestValue')[0]!).trim(), expected);

  const cert = findElements(root, 'X509Certificate')[0]!;
  assert.equal(textOf(cert).trim(), CERT_BODY);
});

// ---------------------------------------------------------------------------
// 検証
// ---------------------------------------------------------------------------

test('生成した署名を自前で検証できる', () => {
  assert.equal(verifyXlsxSignature(SIGNED, PUBLIC_PEM), true);
});

test('署名のない xlsx は検証に失敗する', () => {
  assert.equal(verifyXlsxSignature(SOURCE, PUBLIC_PEM), false);
});

test('別の公開鍵では検証に失敗する', () => {
  assert.equal(verifyXlsxSignature(SIGNED, OTHER_PUBLIC_PEM), false);
});

test('パーツを改ざんすると検証に失敗する', () => {
  const tampered = rewriteZip(SIGNED, (parts) => {
    parts.set('xl/worksheets/sheet1.xml', Buffer.from('<worksheet>tampered</worksheet>'));
  });
  assert.equal(verifyXlsxSignature(tampered, PUBLIC_PEM), false);

  // データ自体は ZIP として読める (ZIP 破損ではなくダイジェスト不一致で落ちる)
  assert.ok(readZip(tampered).has('xl/worksheets/sheet1.xml'));
});

test('パーツを追加・削除すると検証に失敗する', () => {
  const added = rewriteZip(SIGNED, (parts) => {
    parts.set('xl/evil.xml', Buffer.from('<evil/>'));
  });
  assert.equal(verifyXlsxSignature(added, PUBLIC_PEM), false);

  const removed = rewriteZip(SIGNED, (parts) => {
    parts.delete('xl/styles.xml');
  });
  assert.equal(verifyXlsxSignature(removed, PUBLIC_PEM), false);
});

test('壊れた ZIP は検証に失敗する', () => {
  const truncated = SIGNED.subarray(0, SIGNED.length - 10);
  assert.equal(verifyXlsxSignature(truncated, PUBLIC_PEM), false);
});

test('再署名しても署名は 1 つに保たれ、検証できる', () => {
  const resigned = signXlsx(SIGNED, PRIVATE_PEM, CERT_PEM);
  const names = [...readZip(resigned).keys()].filter((name) =>
    name.startsWith('_xmlsignatures/'),
  );
  assert.deepEqual(names.sort(), [
    '_xmlsignatures/_rels/origin.sigs.rels',
    '_xmlsignatures/origin.sigs',
    '_xmlsignatures/sig1.xml',
  ]);
  assert.equal(verifyXlsxSignature(resigned, PUBLIC_PEM), true);
});
