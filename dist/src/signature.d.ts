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
/**
 * .xlsx に XMLDSig 署名を付けた新しいバッファを返す。
 *
 * @param buffer      元の .xlsx (ZIP)
 * @param privateKeyPem RSA 秘密鍵 (PKCS#1 / PKCS#8 PEM)
 * @param certPem     署名者の X.509 証明書 (PEM)。KeyInfo に埋め込む。
 */
export declare function signXlsx(buffer: Buffer, privateKeyPem: string, certPem: string): Buffer;
/**
 * signXlsx が付けた署名を検証する。
 *
 * - SignatureValue を SignedInfo の正規化結果に対して RSA-SHA256 で検証
 * - 各 Reference の DigestValue とパーツの SHA256 を照合
 * - sig1.xml 以外の全パーツが Reference されていることも確認 (追加パーツ検出)
 */
export declare function verifyXlsxSignature(buffer: Buffer, publicKeyPem: string): boolean;
