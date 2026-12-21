/**
 * シートの付加情報 (コメント・ハイパーリンク・条件付き書式・データ検証・保護)
 * の書き込み用 XML 生成。
 *
 * いずれも worksheet XML (または関連パーツ) に差し込む断片を文字列で返す。
 * データは引数で受け取り、Sheet などの既存クラスには依存しない。
 * 外部依存なし。
 */

// ---------------------------------------------------------------------------
// 公開型
// ---------------------------------------------------------------------------

export interface CellComment {
  ref: string;
  author: string;
  text: string;
}

export interface Hyperlink {
  ref: string;
  target: string;
  display?: string;
}

export interface ConditionalFormatRule {
  sqref: string;
  type: string;
  operator?: string;
  formulas: string[];
  priority: number;
  dxfId?: number;
}

export interface DataValidationDef {
  sqref: string;
  type: string;
  operator?: string;
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
  error?: string;
  prompt?: string;
}

export interface ProtectionDef {
  sheet?: boolean;
  passwordHash?: string;
}

// ---------------------------------------------------------------------------
// XML ヘルパ
// ---------------------------------------------------------------------------

const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function escapeXml(value: string): string {
  return value.replace(/[&<>"']/g, (ch) => {
    switch (ch) {
      case '&': return '&amp;';
      case '<': return '&lt;';
      case '>': return '&gt;';
      case '"': return '&quot;';
      default: return '&apos;';
    }
  });
}

/** 属性を 1 つ組み立てる。値が undefined なら空文字列。 */
function attr(name: string, value: string | number | undefined): string {
  return value === undefined ? '' : ` ${name}="${escapeXml(String(value))}"`;
}

/** 前後の空白や改行を含むテキストは xml:space="preserve" を付ける。 */
function textElement(tag: string, value: string): string {
  const preserve = /^\s|\s$|[\r\n\t]/.test(value) ? ' xml:space="preserve"' : '';
  return `<${tag}${preserve}>${escapeXml(value)}</${tag}>`;
}

// ---------------------------------------------------------------------------
// コメント (xl/commentsN.xml)
// ---------------------------------------------------------------------------

/**
 * コメントパーツを生成する。
 *
 * `legacyDrawingRelId` を渡すと、VML 描画への参照
 * (`<legacyDrawing r:id="..."/>`) を commentList の後ろに添える。
 * 通常はシート XML 側に書く要素だが、パッケージ単位でまとめたい呼び出し元の
 * ためにここでも生成できるようにしてある。
 */
export function renderCommentsXml(
  comments: CellComment[],
  legacyDrawingRelId?: string,
): string {
  if (comments.length === 0) return '';

  const authorIds = new Map<string, number>();
  const authors: string[] = [];
  for (const comment of comments) {
    if (!authorIds.has(comment.author)) {
      authorIds.set(comment.author, authors.length);
      authors.push(comment.author);
    }
  }

  const authorsXml = authors
    .map((author) => `<author>${escapeXml(author)}</author>`)
    .join('');

  const commentListXml = comments
    .map((comment) => {
      const authorId = authorIds.get(comment.author) ?? 0;
      return (
        `<comment ref="${escapeXml(comment.ref)}" authorId="${authorId}">` +
        `<text>${textElement('t', comment.text)}</text>` +
        `</comment>`
      );
    })
    .join('');

  const relNs = legacyDrawingRelId === undefined ? '' : ` xmlns:r="${DOC_REL_NS}"`;
  const legacyXml =
    legacyDrawingRelId === undefined
      ? ''
      : `<legacyDrawing r:id="${escapeXml(legacyDrawingRelId)}"/>`;

  return (
    `<comments xmlns="${MAIN_NS}"${relNs}>` +
    `<authors>${authorsXml}</authors>` +
    `<commentList>${commentListXml}</commentList>` +
    legacyXml +
    `</comments>`
  );
}

// ---------------------------------------------------------------------------
// ハイパーリンク
// ---------------------------------------------------------------------------

/** "#..." で始まるターゲットはブック内参照 (location) として扱う。 */
function isInternalTarget(target: string): boolean {
  return target.startsWith('#');
}

/**
 * シート XML に差し込む `<hyperlinks>` 断片を生成する。
 *
 * 外部リンクには出現順に rId1, rId2, ... を振る (内部リンクは消費しない)。
 * 内部リンクは `location` 属性で表す。
 */
export function renderHyperlinksXml(links: Hyperlink[]): string {
  if (links.length === 0) return '';

  let relId = 0;
  const items = links.map((link) => {
    const display = attr('display', link.display);
    if (isInternalTarget(link.target)) {
      return (
        `<hyperlink ref="${escapeXml(link.ref)}"` +
        ` location="${escapeXml(link.target.slice(1))}"${display}/>`
      );
    }
    relId += 1;
    return `<hyperlink ref="${escapeXml(link.ref)}" r:id="rId${relId}"${display}/>`;
  });

  return `<hyperlinks>${items.join('')}</hyperlinks>`;
}

/**
 * ハイパーリンク用の rels 断片 (`<Relationship>` 要素の連結) を生成する。
 *
 * 既存の `<Relationships>` 要素の中にそのまま差し込めるよう、ラッパーは付けない。
 * 外部リンクのみを対象とし、rId は renderHyperlinksXml と同じ規則で振る。
 */
export function renderHyperlinksRels(links: Hyperlink[]): string {
  let relId = 0;
  const rels: string[] = [];
  for (const link of links) {
    if (isInternalTarget(link.target)) continue;
    relId += 1;
    rels.push(
      `<Relationship Id="rId${relId}" Type="${DOC_REL_NS}/hyperlink"` +
        ` Target="${escapeXml(link.target)}" TargetMode="External"/>`,
    );
  }
  return rels.join('');
}

// ---------------------------------------------------------------------------
// 条件付き書式
// ---------------------------------------------------------------------------

/** sqref ごとにまとめた `<conditionalFormatting>` 断片を生成する。 */
export function renderConditionalFormattingXml(rules: ConditionalFormatRule[]): string {
  if (rules.length === 0) return '';

  // sqref の初出順を保ってまとめる。
  const groups = new Map<string, ConditionalFormatRule[]>();
  for (const rule of rules) {
    const list = groups.get(rule.sqref);
    if (list) list.push(rule);
    else groups.set(rule.sqref, [rule]);
  }

  const blocks: string[] = [];
  for (const [sqref, list] of groups) {
    const ruleXml = list
      .map((rule) => {
        const formulas = rule.formulas.map((f) => `<formula>${escapeXml(f)}</formula>`).join('');
        return (
          `<cfRule${attr('type', rule.type)}${attr('operator', rule.operator)}` +
          `${attr('priority', rule.priority)}${attr('dxfId', rule.dxfId)}>` +
          formulas +
          `</cfRule>`
        );
      })
      .join('');
    blocks.push(`<conditionalFormatting sqref="${escapeXml(sqref)}">${ruleXml}</conditionalFormatting>`);
  }

  return blocks.join('');
}

// ---------------------------------------------------------------------------
// データ検証
// ---------------------------------------------------------------------------

/** `<dataValidations>` 断片を生成する。 */
export function renderDataValidationsXml(defs: DataValidationDef[]): string {
  if (defs.length === 0) return '';

  const items = defs
    .map((def) => {
      const attrs =
        attr('sqref', def.sqref) +
        attr('type', def.type) +
        attr('operator', def.operator) +
        (def.allowBlank === undefined ? '' : ` allowBlank="${def.allowBlank ? 1 : 0}"`) +
        attr('error', def.error) +
        attr('prompt', def.prompt);

      const body =
        (def.formula1 === undefined ? '' : textElement('formula1', def.formula1)) +
        (def.formula2 === undefined ? '' : textElement('formula2', def.formula2));

      return body === ''
        ? `<dataValidation${attrs}/>`
        : `<dataValidation${attrs}>${body}</dataValidation>`;
    })
    .join('');

  return `<dataValidations count="${defs.length}">${items}</dataValidations>`;
}

// ---------------------------------------------------------------------------
// シート保護
// ---------------------------------------------------------------------------

/** `<sheetProtection>` 断片を生成する。保護もパスワードも無ければ空文字列。 */
export function renderSheetProtectionXml(def: ProtectionDef): string {
  if (def.sheet === undefined && def.passwordHash === undefined) return '';

  const sheet = def.sheet === false ? '0' : '1';
  const password =
    def.passwordHash === undefined ? '' : ` password="${escapeXml(def.passwordHash)}"`;
  return `<sheetProtection sheet="${sheet}"${password}/>`;
}
