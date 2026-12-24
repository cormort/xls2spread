// 自我檢查：node check.mjs
// 只測「錯了不會當場看出來」的純函式：數字格式與寫回 xlsx 的 XML。版面要在瀏覽器裡看。
import { readFileSync } from 'node:fs';
import assert from 'node:assert/strict';

const src = readFileSync(new URL('./index.html', import.meta.url), 'utf8');
const cut = (from, to) => { const i = src.indexOf(from), j = src.indexOf(to, i); assert(i >= 0 && j > i, `找不到 ${from}`); return src.slice(i, j); };
const { fmtNum, putCell, putBreaks } = new Function(
  cut('const colNum =', 'const BUILTIN_FMT') + cut('function fmtNum', '// 這幾張表都用檔案的內容當索引')
  + cut('function putCell', 'async function exportXlsx') + 'return {fmtNum, putCell, putBreaks};')();

// 數字格式：跟 Excel 顯示的一樣
assert.equal(fmtNum(-1234, '#,##0_);(#,##0)'), '(1,234)');
assert.equal(fmtNum(-1234, '_-* #,##0_-;\\-* #,##0_-;_-* \\-_-;_-@_-'), '-1,234');
assert.equal(fmtNum(0, '_-* #,##0_-;\\-* #,##0_-;_-* \\-_-;_-@_-'), '-');
assert.equal(fmtNum(2.675, '0.00'), '2.68');         // toFixed 會給 2.67
assert.equal(fmtNum(1234567, '#,##0,'), '1,235');    // 尾端逗號＝以千元顯示
assert.equal(fmtNum(1234.5, '0.0'), '1234.5');       // 沒有千分位就不要加
assert.equal(fmtNum(.125, '0.0%'), '12.5%');

// 寫回儲存格：一定要落在自己那一列
const sheet = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2" ht="9"/><row r="4"><c r="B4"><v>4</v></c></row></sheetData>';
const put = ref => putCell(sheet, ref, '<v>9</v>', true);
assert(put('A2').includes('<row r="2" ht="9"><c r="A2"><v>9</v></c></row><row r="4">'));            // 自閉合的空列
assert(put('A3').includes('<row r="2" ht="9"/><row r="3"><c r="A3"><v>9</v></c></row><row r="4">')); // 整列都不存在
assert(put('A4').includes('<row r="4"><c r="A4"><v>9</v></c><c r="B4">'));                           // 依欄序插入
assert(putCell(sheet, 'A3', "<is><t>$& $$ $'</t></is>", false).includes("<t>$& $$ $'</t>"));         // $ 不是取代語法

// 分頁要插在 schema 規定的位置，不然 Excel 開檔會要求修復
const tail = t => putBreaks('<worksheet><pageSetup/>' + t + '</worksheet>', [5]).replace(/<rowBreaks.*?<\/rowBreaks>/, '|');
assert.equal(tail('<ignoredErrors/><drawing/>'), '<worksheet><pageSetup/>|<ignoredErrors/><drawing/></worksheet>');
assert.equal(tail('<extLst><ext/></extLst>'), '<worksheet><pageSetup/>|<extLst><ext/></extLst></worksheet>');
assert.equal(tail(''), '<worksheet><pageSetup/>|</worksheet>');
assert.equal(tail('<rowBreaks count="1"><brk id="2"/></rowBreaks><colBreaks/>'), '<worksheet><pageSetup/>|<colBreaks/></worksheet>');

console.log('全部通過');
