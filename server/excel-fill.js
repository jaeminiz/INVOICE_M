var args = WScript.Arguments;
if (args.length < 3) {
  WScript.Echo('usage');
  WScript.Quit(1);
}

function readUtf8(filePath) {
  var stream = new ActiveXObject('ADODB.Stream');
  stream.Type = 2;
  stream.Charset = 'utf-8';
  stream.Open();
  stream.LoadFromFile(filePath);
  var text = stream.ReadText();
  stream.Close();
  return text;
}

function writeCell(ws, address, value) {
  ws.Range(address).Value = value;
}

function clearRange(ws, address) {
  ws.Range(address).ClearContents();
}

var payloadPath = args.Item(0);
var templatePath = args.Item(1);
var outputXlsPath = args.Item(2);
var outputPdfPath = args.length > 3 ? args.Item(3) : '';
var excel = null;
var workbook = null;

try {
var payload = eval('(' + readUtf8(payloadPath) + ')');
excel = new ActiveXObject('Excel.Application');
excel.DisplayAlerts = false;
excel.Visible = false;

workbook = excel.Workbooks.Open(templatePath);
var ws = workbook.Worksheets(1);

writeCell(ws, 'H6', payload.toName || '[정보 없음]');
writeCell(ws, 'H7', payload.toCompany || '[정보 없음]');
writeCell(ws, 'N6', payload.invoiceDate || '');
writeCell(ws, 'H20', payload.invoiceNumber || '');
writeCell(ws, 'H21', payload.projectNo || '[정보 없음]');
writeCell(ws, 'H22', payload.orderNo || '[정보 없음]');
clearRange(ws, 'A27:Q48');

for (var row = 0; row < payload.lines.length; row += 1) {
  var line = payload.lines[row];
  var excelRow = 27 + row;
  if (line.index) writeCell(ws, 'A' + excelRow, line.index);
  if (line.name) writeCell(ws, 'E' + excelRow, line.name);
  if (line.qty) writeCell(ws, 'K' + excelRow, line.qty);
  if (line.unitPrice) writeCell(ws, 'L' + excelRow, line.unitPrice);
  if (line.amount) writeCell(ws, 'O' + excelRow, line.amount);
  if (line.remark) writeCell(ws, 'Q' + excelRow, line.remark);
}

writeCell(ws, 'O51', payload.totalText || '0');
workbook.SaveAs(outputXlsPath, 56);
if (outputPdfPath) workbook.ExportAsFixedFormat(0, outputPdfPath);
workbook.Close(false);
excel.Quit();
} catch (error) {
  try {
    if (workbook) workbook.Close(false);
  } catch (closeError) {}
  try {
    if (excel) excel.Quit();
  } catch (quitError) {}
  WScript.Echo(error.message || error.description || String(error));
  WScript.Quit(1);
}
