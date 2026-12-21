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
/** CFB コンテナ内の全ストリーム (type 2) を名前で引ける形で返す。 */
export declare function readCfbStreams(buf: Buffer): Map<string, Buffer>;
/** CFB シグネチャ (暗号化された Office ファイル) かどうか。 */
export declare function isEncrypted(buf: Buffer): boolean;
/**
 * 平文の .xlsx をパスワードで暗号化する (ECMA-376 Agile Encryption)。
 * 戻り値は CFB コンテナのバイト列。
 */
export declare function encryptXlsx(plain: Buffer, password: string): Buffer;
/**
 * 暗号化された .xlsx をパスワードで復号する。
 * パスワードが違う場合や改ざんされている場合は例外を投げる。
 */
export declare function decryptXlsx(encrypted: Buffer, password: string): Buffer;
