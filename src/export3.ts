/**
 * MHTML (MIME マルチパート) 出力。
 */

import { toHtml } from './export.ts';
import type { Workbook } from './workbook.ts';

/** HTML を MHTML (multipart/related) として包む。 */
export function toMhtml(workbook: Workbook, options?: { sheet?: string }): string {
  const html = toHtml(workbook, options);
  const boundary = '----=_NextPart_000_0000_01';

  return [
    'MIME-Version: 1.0',
    `Content-Type: multipart/related; type="text/html"; boundary="${boundary}"`,
    '',
    `--${boundary}`,
    'Content-Type: text/html; charset="utf-8"',
    'Content-Transfer-Encoding: 8bit',
    'Content-Location: file:///sheet.htm',
    '',
    html,
    '',
    `--${boundary}--`,
    '',
  ].join('\r\n');
}
