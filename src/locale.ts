/**
 * ロケール設定。
 *
 * Excel の一部の関数はロケールに依存する:
 *  - DOLLAR の通貨記号 ($ / ¥)
 *  - INFO("recalc") の表示 ("Automatic" / "自動")
 *
 * 環境変数 XLC_LOCALE で初期値を決められる (既定: en-US)。
 */

export type Locale = 'en-US' | 'ja-JP';

let current: Locale = process.env.XLC_LOCALE === 'ja-JP' ? 'ja-JP' : 'en-US';

export function setLocale(locale: Locale): void {
  current = locale;
}

export function getLocale(): Locale {
  return current;
}

/** ロケールごとの通貨記号。 */
export function currencySymbol(): string {
  return current === 'ja-JP' ? '¥' : '$';
}
