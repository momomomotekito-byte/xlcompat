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
export declare function setLocale(locale: Locale): void;
export declare function getLocale(): Locale;
/** ロケールごとの通貨記号。 */
export declare function currencySymbol(): string;
