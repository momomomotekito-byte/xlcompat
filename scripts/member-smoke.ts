/**
 * Sheet / Workbook のすべての公開メンバーを実引数で呼び、例外が出ないことを確認する。
 *
 *   node scripts/member-smoke.ts
 */
import * as xl from '../src/index.ts';

let checked = 0;
const failures: string[] = [];

function check(name: string, fn: () => void): void {
  checked++;
  try {
    fn();
  } catch (e) {
    failures.push(`${name}: ${(e as Error).message}`);
  }
}

const sheet = new xl.Sheet('S');
const wb = new xl.Workbook();
wb.addSheet('S');

// ---- Sheet ----
check('set/get', () => {
  sheet.set('A1', 10);
  sheet.set('A2', 20);
  sheet.set('A3', 'text');
  if (sheet.get('A1') !== 10) throw new Error('get');
});
check('setFormula/getFormula', () => {
  sheet.setFormula('B1', '=A1+A2');
  if (sheet.getFormula('B1') !== '=A1+A2') throw new Error('getFormula');
});
check('setFormat/getFormat', () => { sheet.setFormat('A1', '#,##0.00'); if (sheet.getFormat('A1') !== '#,##0.00') throw new Error('fmt'); });
check('setFont/getFont', () => { sheet.setFont('A1', { bold: true, color: 'FF0000' }); if (!sheet.getFont('A1')?.bold) throw new Error('font'); });
check('setFill/getFill', () => { sheet.setFill('A1', { color: 'FFFF00' }); if (sheet.getFill('A1')?.color !== 'FFFF00') throw new Error('fill'); });
check('setAlignment/getAlignment', () => { sheet.setAlignment('A1', { horizontal: 'center', wrapText: true }); if (sheet.getAlignment('A1')?.horizontal !== 'center') throw new Error('align'); });
check('setBorder/getBorder', () => { sheet.setBorder('A1', { top: 'thin:000000' }); if (sheet.getBorder('A1')?.top !== 'thin:000000') throw new Error('border'); });
check('setColumnWidth/getColumnWidth', () => { sheet.setColumnWidth(0, 20); if (sheet.getColumnWidth(0) !== 20) throw new Error('cw'); });
check('setRowHeight/getRowHeight', () => { sheet.setRowHeight(0, 30); if (sheet.getRowHeight(0) !== 30) throw new Error('rh'); });
check('setColumnHidden/isColumnHidden', () => { sheet.setColumnHidden(1, true); if (!sheet.isColumnHidden(1)) throw new Error('ch'); });
check('setRowHidden/isRowHidden', () => { sheet.setRowHidden(1, true); if (!sheet.isRowHidden(1)) throw new Error('rh2'); });
check('setRowOutlineLevel/getRowOutlineLevel', () => { sheet.setRowOutlineLevel(1, 2); if (sheet.getRowOutlineLevel(1) !== 2) throw new Error('outline'); });
check('addMergedRange/mergedRanges', () => { sheet.addMergedRange('D1', 'E1'); if (sheet.mergedRanges.length !== 1) throw new Error('merge'); });
check('setFreezePanes/getFreezePanes', () => { sheet.setFreezePanes('B2'); if (sheet.getFreezePanes() !== 'B2') throw new Error('freeze'); });
check('setTabColor/getTabColor', () => { sheet.setTabColor('00FF00'); if (sheet.getTabColor() !== '00FF00') throw new Error('tab'); });
check('setHidden/isHidden', () => { sheet.setHidden(true); if (!sheet.isHidden()) throw new Error('hidden'); sheet.setHidden(false); });
check('setAutoFilter/getAutoFilter', () => { sheet.setAutoFilter('A1:C3'); if (sheet.getAutoFilter() !== 'A1:C3') throw new Error('af'); });
check('setPageSetup/getPageSetup', () => { sheet.setPageSetup({ orientation: 'landscape', printArea: 'A1:C3' }); if (sheet.getPageSetup()?.orientation !== 'landscape') throw new Error('ps'); });
check('setProtection/protection', () => { sheet.setProtection({ sheet: true }); if (!sheet.protection) throw new Error('prot'); });
check('addComment/comments', () => { sheet.addComment({ ref: 'F1', author: 'me', text: 'hi' }); if (sheet.comments.length !== 1) throw new Error('comment'); });
check('addHyperlink/hyperlinks', () => { sheet.addHyperlink({ ref: 'F2', target: 'https://x' }); if (sheet.hyperlinks.length !== 1) throw new Error('link'); });
check('addConditionalFormat/conditionalFormats', () => {
  sheet.addConditionalFormat({ sqref: 'A1:A3', type: 'cellIs', operator: 'greaterThan', formulas: ['5'], priority: 1 });
  if (sheet.conditionalFormats.length !== 1) throw new Error('cf');
});
check('addDataValidation/dataValidations', () => {
  sheet.addDataValidation({ sqref: 'A1:A3', type: 'list', formula1: '"a,b"' });
  if (sheet.dataValidations.length !== 1) throw new Error('dv');
});
check('setRichText/getRichText', () => {
  sheet.setRichText('G1', [{ text: 'a', bold: true }, { text: 'b' }]);
  if (sheet.getRichText('G1')?.length !== 2) throw new Error('rich');
});
check('entries', () => {
  if (sheet.cellEntries().length === 0) throw new Error('cellEntries');
  if (sheet.formulaEntries().length === 0) throw new Error('formulaEntries');
  if (sheet.formatEntries().length === 0) throw new Error('formatEntries');
  if (sheet.fontEntries().length === 0) throw new Error('fontEntries');
  if (sheet.fillEntries().length === 0) throw new Error('fillEntries');
  if (sheet.alignmentEntries().length === 0) throw new Error('alignmentEntries');
  if (sheet.borderEntries().length === 0) throw new Error('borderEntries');
  if (sheet.columnWidthEntries().length === 0) throw new Error('columnWidthEntries');
  if (sheet.rowHeightEntries().length === 0) throw new Error('rowHeightEntries');
  if (sheet.hiddenColumnEntries().length === 0) throw new Error('hiddenColumnEntries');
  if (sheet.hiddenRowEntries().length === 0) throw new Error('hiddenRowEntries');
  if (sheet.rowOutlineEntries().length === 0) throw new Error('rowOutlineEntries');
  if (sheet.richTextEntries().length === 0) throw new Error('richTextEntries');
});
check('getRange', () => { const r = sheet.getRange('A1', 'A2'); if (r.length !== 2) throw new Error('range'); });
check('sortRange', () => {
  const s2 = new xl.Sheet();
  s2.set('A1', 3); s2.set('A2', 1); s2.set('A3', 2);
  s2.sortRange('A1:A3', 0, 'asc');
  if (s2.get('A1') !== 1) throw new Error('sort');
});
check('autofitColumns', () => {
  const s2 = new xl.Sheet();
  s2.set('A1', 'long text here');
  s2.autofitColumns();
  if ((s2.getColumnWidth(0) ?? 0) <= 0) throw new Error('autofit');
});

// ---- Workbook ----
check('addSheet/getSheet/hasSheet/sheetNames', () => {
  wb.addSheet('T');
  if (!wb.hasSheet('T') || wb.getSheet('T') === undefined || !wb.sheetNames().includes('T')) throw new Error('sheets');
});
check('addExistingSheet', () => { wb.addExistingSheet(new xl.Sheet('U')); if (!wb.hasSheet('U')) throw new Error('existing'); });
check('activeSheet/activeSheetName/setActiveSheet', () => {
  wb.setActiveSheet('T');
  if (wb.activeSheetName !== 'T' || wb.activeSheet?.name !== 'T') throw new Error('active');
});
check('setName/getName/nameEntries', () => {
  wb.setName('X', 'S!A1');
  if (wb.getName('X') !== 'S!A1' || wb.nameEntries().length === 0) throw new Error('names');
});
check('setProperties/getProperties', () => {
  wb.setProperties({ title: 'T', creator: 'me' });
  if (wb.getProperties().title !== 'T') throw new Error('props');
});
check('setTheme/getTheme', () => { wb.setTheme('<a:theme/>'); if (wb.getTheme() !== '<a:theme/>') throw new Error('theme'); });
check('setExternalValue/getExternalValue', () => {
  wb.setExternalValue('B.xlsx', 'S1', 'A1', 9);
  if (wb.getExternalValue('B.xlsx', 'S1', 'A1') !== 9) throw new Error('ext');
});
check('addTable/getTable/tables', () => {
  wb.addTable({ name: 'Tbl', displayName: 'Tbl', ref: 'A1:B3', headerRowCount: 1, totalsRowCount: 0, columns: ['a', 'b'], sheet: 'S' });
  if (wb.getTable('Tbl') === undefined || wb.tables.length === 0) throw new Error('table');
});
check('addChart/charts', () => { wb.addChart({ type: 'column', title: 'c', series: [] }); if (wb.charts.length === 0) throw new Error('chart'); });
check('addPivot/pivots', () => { wb.addPivot({ fields: [{ sourceIndex: 0, name: 'a', area: 'row' }] }); if (wb.pivots.length === 0) throw new Error('pivot'); });
check('addImage/images', () => {
  wb.addImage({ data: Buffer.from([1, 2, 3]), extension: 'png', anchor: { fromCol: 0, fromRow: 0, toCol: 1, toRow: 1 } });
  if (wb.images.length === 0) throw new Error('image');
});
check('addShape/shapes', () => {
  wb.addShape({ text: 'x', anchor: { fromCol: 0, fromRow: 0, toCol: 1, toRow: 1 } });
  if (wb.shapes.length === 0) throw new Error('shape');
});
check('setVbaProject/vbaProject', () => {
  wb.setVbaProject(Buffer.from([0, 1, 2]));
  if (wb.vbaProject === undefined) throw new Error('vba');
});

console.log(`checked: ${checked}, failures: ${failures.length}`);
for (const f of failures) console.log('  FAIL ' + f);
if (failures.length > 0) process.exitCode = 1;
