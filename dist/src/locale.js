/**
 * ロケール設定。
 *
 * Excel の一部の関数はロケールに依存する:
 *  - DOLLAR の通貨記号 ($ / ¥)
 *  - INFO("recalc") の表示 ("Automatic" / "自動")
 *
 * 環境変数 XLC_LOCALE で初期値を決められる (既定: en-US)。
 */
let current = process.env.XLC_LOCALE === 'ja-JP' ? 'ja-JP' : 'en-US';
export function setLocale(locale) {
    current = locale;
}
export function getLocale() {
    return current;
}
/** ロケールごとの通貨記号。 */
export function currencySymbol() {
    return current === 'ja-JP' ? '¥' : '$';
}
