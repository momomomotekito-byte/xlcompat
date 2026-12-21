/**
 * ストリーミング .xlsx (OOXML) ライター。
 *
 * - シート XML を行ごとに生成し、raw deflate で圧縮しながら出力ファイルへ
 *   逐次書き込む。全行をメモリに保持しない。
 * - ZIP は自前で組む。シートの圧縮後サイズは書くまで分からないので、
 *   ローカルヘッダは 0 で書いておき、データ書き込み後に CRC / サイズを
 *   パッチする。セントラルディレクトリは最後にまとめて書く。
 * - 文字列は sharedStrings を使わずインライン文字列 (t="inlineStr")。
 * - 数式は <f>、キャッシュ値は <v>。
 *
 * 外部依存なし。
 *
 * 注意: close(): void は同期 API のため、deflate は createDeflateRaw() が
 * 初期化する native handle を同期的に駆動する。内部 API が使えない環境では
 * 行データをバッファし、close() 時に deflateRawSync でまとめて圧縮する
 * (出力は同じく正しい .xlsx)。
 */
import type { ExcelValue } from './value.ts';
/**
 * .xlsx をストリーミング書き込みする。
 *
 * 行・列は 0 始まり (Sheet / parseRef と同じ規約)。
 * `writeRow(0, [{ col: 0, value: 42 }])` は A1 に 42 を書く。
 */
export declare class XlsxStreamWriter {
    private readonly path;
    private readonly sheetName;
    private readonly fd;
    private offset;
    private readonly deflater;
    private readonly crc;
    private readonly sheetNameBuf;
    private readonly sheetHeaderOffset;
    private sheetCompressedSize;
    private sheetUncompressedSize;
    private readonly central;
    private closed;
    constructor(path: string, sheetName?: string);
    /** 1 行分のセルを書き込む。rowIndex / col は 0 始まり。 */
    writeRow(rowIndex: number, cells: {
        col: number;
        value: ExcelValue;
        formula?: string;
    }[]): void;
    /** シートを終端し、ZIP を完成させる。以降 writeRow はできない。 */
    close(): void;
    private pushXml;
    /** 小さなパーツを 1 エントリとして書く。 */
    private writeEntry;
    private writeRaw;
    private writeCentralDirectory;
}
