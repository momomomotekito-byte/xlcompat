/**
 * MHTML (MIME マルチパート) 出力。
 */
import type { Workbook } from './workbook.ts';
/** HTML を MHTML (multipart/related) として包む。 */
export declare function toMhtml(workbook: Workbook, options?: {
    sheet?: string;
}): string;
