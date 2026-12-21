/**
 * グラフ定義 (DrawingML chart XML) の読み書き。
 *
 * - parseChart: xl/charts/chartN.xml を ChartDefinition に変換する
 * - renderChart: ChartDefinition から最小限の chart XML を生成する
 * - seriesFromRange: シート名と参照範囲から ChartSeries を組み立てる
 *
 * XML の読み取りには xlsx.ts の parseXml (名前空間を意識しない簡易パーサ) を使う。
 * 要素名は "c:barChart" のように接頭辞付きで現れるため、ローカル名で比較する。
 */

import { parseXml } from './xlsx.ts';
import type { XmlElement } from './xlsx.ts';

export type ChartType = 'bar' | 'column' | 'line' | 'pie' | 'scatter' | 'area' | 'unknown';

export interface ChartSeries {
  /** 系列名の参照 (例: "Sheet1!$B$1") */
  nameRef: string | null;
  /** 項目 (カテゴリ) の参照 (例: "Sheet1!$A$2:$A$10") */
  categoryRef: string | null;
  /** 値の参照 (例: "Sheet1!$B$2:$B$10") */
  valueRef: string | null;
}

/** 凡例の位置。'none' は凡例を表示しない。 */
export type ChartLegendPosition = 'none' | 'right' | 'bottom' | 'top' | 'left';

/** 軸タイトル。省略された軸はタイトルを持たない。 */
export interface ChartAxisTitles {
  category?: string;
  value?: string;
}

export interface ChartDefinition {
  type: ChartType;
  title: string | null;
  series: ChartSeries[];
  /** 凡例の位置。省略時は凡例なし扱い (後方互換)。 */
  legend?: ChartLegendPosition;
  /** 軸タイトル。省略時は軸タイトルなし。 */
  axisTitles?: ChartAxisTitles;
  /** データラベルを表示するか。true のときだけ <c:dLbls> を出す。 */
  dataLabels?: boolean;
  /** グラフのスタイル番号 (<c:style val="..."/>)。 */
  style?: number;
}

// ---------------------------------------------------------------------------
// XML ヘルパー (xlsx.ts の非公開ヘルパーと同じ考え方)
// ---------------------------------------------------------------------------

/** "c:barChart" -> "barChart" */
function localName(name: string): string {
  const i = name.indexOf(':');
  return i < 0 ? name : name.slice(i + 1);
}

function childElements(el: XmlElement, local?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const child of el.children) {
    if (typeof child === 'string') continue;
    if (local === undefined || localName(child.name) === local) out.push(child);
  }
  return out;
}

function collectElements(el: XmlElement, local: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const child of el.children) {
    if (typeof child === 'string') continue;
    if (localName(child.name) === local) out.push(child);
    out.push(...collectElements(child, local));
  }
  return out;
}

function firstDescendant(el: XmlElement, local: string): XmlElement | undefined {
  for (const child of el.children) {
    if (typeof child === 'string') continue;
    if (localName(child.name) === local) return child;
    const found = firstDescendant(child, local);
    if (found) return found;
  }
  return undefined;
}

function textContent(el: XmlElement): string {
  let out = '';
  for (const child of el.children) out += typeof child === 'string' ? child : textContent(child);
  return out;
}

// ---------------------------------------------------------------------------
// parseChart
// ---------------------------------------------------------------------------

/** グラフ種類を表す要素 (ローカル名) -> ChartType。barChart は barDir で後から分岐する。 */
const CHART_TYPE_ELEMENTS: Record<string, ChartType> = {
  barChart: 'bar',
  lineChart: 'line',
  pieChart: 'pie',
  scatterChart: 'scatter',
  areaChart: 'area',
};

/** 文書順で最初のグラフ種類要素を探す。 */
function findChartElement(el: XmlElement): XmlElement | undefined {
  for (const child of childElements(el)) {
    if (CHART_TYPE_ELEMENTS[localName(child.name)] !== undefined) return child;
    const found = findChartElement(child);
    if (found) return found;
  }
  return undefined;
}

function chartTypeOf(el: XmlElement): ChartType {
  const name = localName(el.name);
  if (name === 'barChart') {
    // barDir="bar" は横棒、それ以外 (col や属性なし) は縦棒として扱う。
    const dir = childElements(el, 'barDir')[0];
    return dir?.attrs.val === 'bar' ? 'bar' : 'column';
  }
  return CHART_TYPE_ELEMENTS[name] ?? 'unknown';
}

/** コンテナ内の最初の <c:f> の文字列。 */
function refText(container: XmlElement | undefined): string | null {
  if (!container) return null;
  const f = firstDescendant(container, 'f');
  return f ? textContent(f) : null;
}

function parseSeries(ser: XmlElement): ChartSeries {
  const nameRef = refText(childElements(ser, 'tx')[0]);

  // 規格上は c:tx の中にあるが、直接 c:f を持つ形にも耐える。
  const directF = childElements(ser, 'f')[0];
  const name = nameRef ?? (directF ? textContent(directF) : null);

  // 散布図は c:cat/c:val ではなく c:xVal/c:yVal を使う。
  const categoryRef =
    refText(childElements(ser, 'cat')[0]) ?? refText(childElements(ser, 'xVal')[0]);
  const valueRef =
    refText(childElements(ser, 'val')[0]) ?? refText(childElements(ser, 'yVal')[0]);

  return { nameRef: name, categoryRef, valueRef };
}

/**
 * chart XML (xl/charts/chartN.xml) を読み取る。
 *
 * 種類は <c:barChart> などの要素から、タイトルは <c:title> 内の <a:t> から、
 * 系列は <c:ser> 内の <c:tx>/<c:cat>/<c:val> (散布図は <c:xVal>/<c:yVal>) の
 * <c:f> から取得する。
 */
/** <c:legendPos val="r"/> のような値を ChartLegendPosition に変換する。 */
function legendFromXml(value: string | undefined): ChartLegendPosition | undefined {
  switch (value) {
    case 'r': return 'right';
    case 'b': return 'bottom';
    case 't': return 'top';
    case 'l': return 'left';
    default: return undefined;
  }
}

/** 軸要素 (<c:catAx>/<c:valAx>) 直下の <c:title> からテキストを取り出す。 */
function axisTitleText(axis: XmlElement | undefined): string | undefined {
  if (!axis) return undefined;
  const titleEl = childElements(axis, 'title')[0];
  if (!titleEl) return undefined;
  const runs = collectElements(titleEl, 't');
  return runs.length > 0 ? runs.map(textContent).join('') : undefined;
}

export function parseChart(xml: string): ChartDefinition {
  const root = parseXml(xml);
  const chartEl = findChartElement(root);
  const type: ChartType = chartEl ? chartTypeOf(chartEl) : 'unknown';

  // グラフタイトルは <c:chart> 直下の <c:title>。軸タイトルと混同しないよう
  // plotArea の中は見ない (chart 要素が無い XML では従来どおり最初の title)。
  const chartContainer =
    localName(root.name) === 'chart' ? root : firstDescendant(root, 'chart');
  const titleEl = chartContainer
    ? childElements(chartContainer, 'title')[0]
    : firstDescendant(root, 'title');
  let title: string | null = null;
  if (titleEl) {
    const runs = collectElements(titleEl, 't');
    if (runs.length > 0) title = runs.map(textContent).join('');
  }

  const series = collectElements(root, 'ser').map(parseSeries);

  const def: ChartDefinition = { type, title, series };

  const legendEl =
    (chartContainer && childElements(chartContainer, 'legend')[0])
    || firstDescendant(root, 'legend');
  if (legendEl) {
    const posEl = childElements(legendEl, 'legendPos')[0];
    const pos = legendFromXml(posEl?.attrs.val ?? 'r');
    if (pos !== undefined) def.legend = pos;
  }

  const catAx = firstDescendant(root, 'catAx');
  const valAxes = collectElements(root, 'valAx');
  let categoryTitle = axisTitleText(catAx);
  let valueTitle = axisTitleText(valAxes[0]);
  // 散布図は X 軸も valAx になる。1 本目を項目軸、2 本目を値軸として扱う。
  if (type === 'scatter' && !catAx && valAxes.length >= 2) {
    categoryTitle = axisTitleText(valAxes[0]);
    valueTitle = axisTitleText(valAxes[1]);
  }
  if (categoryTitle !== undefined || valueTitle !== undefined) {
    const axisTitles: ChartAxisTitles = {};
    if (categoryTitle !== undefined) axisTitles.category = categoryTitle;
    if (valueTitle !== undefined) axisTitles.value = valueTitle;
    def.axisTitles = axisTitles;
  }

  if (collectElements(root, 'dLbls').length > 0) def.dataLabels = true;

  const styleEl = childElements(root, 'style')[0] ?? firstDescendant(root, 'style');
  if (styleEl?.attrs.val !== undefined) {
    const style = Number(styleEl.attrs.val);
    if (Number.isFinite(style)) def.style = style;
  }

  return def;
}

// ---------------------------------------------------------------------------
// renderChart
// ---------------------------------------------------------------------------

function escapeXml(text: string): string {
  return text.replace(/[&<>"']/g, (ch) => {
    switch (ch) {
      case '&': return '&amp;';
      case '<': return '&lt;';
      case '>': return '&gt;';
      case '"': return '&quot;';
      default: return '&apos;';
    }
  });
}

/** グラフ内で軸を対応付けるための固定 ID。 */
const AX1 = '111111111';
const AX2 = '222222222';

function chartElementFor(type: ChartType): string | undefined {
  switch (type) {
    case 'bar':
    case 'column':
      return 'barChart';
    case 'line':
      return 'lineChart';
    case 'pie':
      return 'pieChart';
    case 'scatter':
      return 'scatterChart';
    case 'area':
      return 'areaChart';
    case 'unknown':
      return undefined;
  }
}

function renderSeries(type: ChartType, series: ChartSeries, index: number): string {
  const parts: string[] = [`<c:ser><c:idx val="${index}"/><c:order val="${index}"/>`];

  if (series.nameRef !== null) {
    parts.push(`<c:tx><c:strRef><c:f>${escapeXml(series.nameRef)}</c:f></c:strRef></c:tx>`);
  }

  if (type === 'scatter') {
    // 散布図は c:cat/c:val ではなく c:xVal/c:yVal を使う。
    if (series.categoryRef !== null) {
      parts.push(`<c:xVal><c:numRef><c:f>${escapeXml(series.categoryRef)}</c:f></c:numRef></c:xVal>`);
    }
    if (series.valueRef !== null) {
      parts.push(`<c:yVal><c:numRef><c:f>${escapeXml(series.valueRef)}</c:f></c:numRef></c:yVal>`);
    }
  } else {
    if (series.categoryRef !== null) {
      parts.push(`<c:cat><c:strRef><c:f>${escapeXml(series.categoryRef)}</c:f></c:strRef></c:cat>`);
    }
    if (series.valueRef !== null) {
      parts.push(`<c:val><c:numRef><c:f>${escapeXml(series.valueRef)}</c:f></c:numRef></c:val>`);
    }
  }

  parts.push('</c:ser>');
  return parts.join('');
}

/** 軸タイトル (<c:title>)。軸要素の中に置く。 */
function renderAxisTitle(text: string): string {
  return (
    '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r>'
    + `<a:t>${escapeXml(text)}</a:t>`
    + '</a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
  );
}

/** カテゴリ軸 + 値軸 (棒・折れ線・面グラフ用)。 */
function renderCategoryAxes(axisTitles?: ChartAxisTitles): string {
  const catTitle =
    axisTitles?.category !== undefined ? renderAxisTitle(axisTitles.category) : '';
  const valTitle =
    axisTitles?.value !== undefined ? renderAxisTitle(axisTitles.value) : '';
  return (
    `<c:catAx><c:axId val="${AX1}"/><c:scaling><c:orientation val="minMax"/></c:scaling>`
    + `<c:delete val="0"/><c:axPos val="b"/>${catTitle}<c:tickLblPos val="nextTo"/>`
    + `<c:crossAx val="${AX2}"/><c:crosses val="autoZero"/><c:auto val="1"/>`
    + '<c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>'
    + `<c:valAx><c:axId val="${AX2}"/><c:scaling><c:orientation val="minMax"/></c:scaling>`
    + `<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>${valTitle}`
    + `<c:crossAx val="${AX1}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`
  );
}

/** 散布図用の値軸 2 本 (X 軸 = 下、Y 軸 = 左)。 */
function renderScatterAxes(axisTitles?: ChartAxisTitles): string {
  const catTitle =
    axisTitles?.category !== undefined ? renderAxisTitle(axisTitles.category) : '';
  const valTitle =
    axisTitles?.value !== undefined ? renderAxisTitle(axisTitles.value) : '';
  return (
    `<c:valAx><c:axId val="${AX1}"/><c:scaling><c:orientation val="minMax"/></c:scaling>`
    + `<c:delete val="0"/><c:axPos val="b"/>${catTitle}`
    + `<c:crossAx val="${AX2}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
    + `<c:valAx><c:axId val="${AX2}"/><c:scaling><c:orientation val="minMax"/></c:scaling>`
    + `<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>${valTitle}`
    + `<c:crossAx val="${AX1}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`
  );
}

function renderTitle(title: string): string {
  return (
    '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r>'
    + `<a:t>${escapeXml(title)}</a:t>`
    + '</a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
  );
}

/**
 * 最小限の chart XML を生成する。
 *
 * Excel で開ける完全なファイルを目的としないが、
 * parseChart(renderChart(def)) が type/title/series を復元できる形にする。
 * 未知の種類 (unknown) でも系列を失わないよう、系列は plotArea 直下に置く。
 */
export function renderChart(def: ChartDefinition): string {
  const parts: string[] = [];
  parts.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
  parts.push(
    '<c:chartSpace'
    + ' xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    + '>',
  );
  if (def.style !== undefined) parts.push(`<c:style val="${def.style}"/>`);
  parts.push('<c:chart>');

  if (def.title !== null) parts.push(renderTitle(def.title));

  parts.push('<c:plotArea><c:layout/>');

  const tag = chartElementFor(def.type);
  const seriesXml = def.series.map((s, i) => renderSeries(def.type, s, i)).join('');
  const labelsXml = def.dataLabels === true ? '<c:dLbls/>' : '';

  if (tag !== undefined) {
    parts.push(`<c:${tag}>`);
    if (def.type === 'bar' || def.type === 'column') {
      // barDir は barChart の最初の子要素でなければならない。
      parts.push(`<c:barDir val="${def.type === 'bar' ? 'bar' : 'col'}"/>`);
      parts.push('<c:grouping val="clustered"/><c:varyColors val="0"/>');
      parts.push(seriesXml, labelsXml);
      parts.push(`<c:axId val="${AX1}"/><c:axId val="${AX2}"/>`);
    } else if (def.type === 'line') {
      parts.push('<c:grouping val="standard"/><c:varyColors val="0"/>');
      parts.push(seriesXml, labelsXml);
      parts.push(`<c:axId val="${AX1}"/><c:axId val="${AX2}"/>`);
    } else if (def.type === 'area') {
      parts.push('<c:grouping val="standard"/><c:varyColors val="0"/>');
      parts.push(seriesXml, labelsXml);
      parts.push(`<c:axId val="${AX1}"/><c:axId val="${AX2}"/>`);
    } else if (def.type === 'pie') {
      // 円グラフは軸を持たない。
      parts.push('<c:varyColors val="1"/>');
      parts.push(seriesXml, labelsXml);
    } else if (def.type === 'scatter') {
      parts.push('<c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>');
      parts.push(seriesXml, labelsXml);
      parts.push(`<c:axId val="${AX1}"/><c:axId val="${AX2}"/>`);
    }
    parts.push(`</c:${tag}>`);
  } else {
    // 未知の種類: 系列を失わないことを優先する (Excel 用のグラフ要素は作れない)。
    parts.push(seriesXml, labelsXml);
  }

  // Excel は軸付きグラフに軸要素 (catAx / valAx) を要求する。
  if (def.type === 'scatter') {
    parts.push(renderScatterAxes(def.axisTitles));
  } else if (def.type !== 'pie' && def.type !== 'unknown') {
    parts.push(renderCategoryAxes(def.axisTitles));
  }

  parts.push('</c:plotArea>');

  // 凡例は plotArea の後ろ。'none' は要素自体を出さない (Excel と同じ表現)。
  if (def.legend !== undefined && def.legend !== 'none') {
    const pos = def.legend === 'right' ? 'r'
      : def.legend === 'bottom' ? 'b'
      : def.legend === 'top' ? 't'
      : 'l';
    parts.push(`<c:legend><c:legendPos val="${pos}"/><c:overlay val="0"/></c:legend>`);
  }

  parts.push('<c:plotVisOnly val="1"/>');
  parts.push('</c:chart>');
  parts.push('</c:chartSpace>');

  return parts.join('');
}

// ---------------------------------------------------------------------------
// seriesFromRange
// ---------------------------------------------------------------------------

/** シート名を数式内で安全に書ける形にする (必要なときだけ '...' で囲む)。 */
function quoteSheetName(name: string): string {
  if (name.length >= 2 && name.startsWith("'") && name.endsWith("'")) return name;
  const looksLikeRef = /^\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(name);
  const isBoolean = /^(TRUE|FALSE)$/i.test(name);
  const hasSpecial = /[\s'!\[\]:*?/\\]/.test(name);
  if (!hasSpecial && !looksLikeRef && !isBoolean) return name;
  return "'" + name.replace(/'/g, "''") + "'";
}

/**
 * シート名と参照文字列から ChartSeries を組み立てる。
 *
 * 参照は絶対参照 ($A$1 など) を想定し、そのまま結合する。
 * 空文字の参照は null になる。
 */
export function seriesFromRange(
  sheetName: string,
  nameCell: string,
  categoryRange: string,
  valueRange: string,
): ChartSeries {
  const prefix = quoteSheetName(sheetName) + '!';
  const build = (ref: string): string | null => (ref.trim() === '' ? null : prefix + ref);
  return {
    nameRef: build(nameCell),
    categoryRef: build(categoryRange),
    valueRef: build(valueRange),
  };
}
