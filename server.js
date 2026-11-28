const express = require('express');
const path = require('path');
const ExcelJS = require('exceljs');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.urlencoded({ extended: true }));
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

app.post('/generate', async (req, res) => {
  try {
    const title = (req.body.title || '自動作成リスト').trim();
    const itemName = (req.body.itemName || 'サンプル項目').trim();
    const quantity = Number(req.body.quantity || 1);
    const note = (req.body.note || '').trim();

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('出力データ');

    sheet.mergeCells('A1:D1');
    const titleCell = sheet.getCell('A1');
    titleCell.value = title;
    titleCell.font = { bold: true, size: 14 };
    titleCell.alignment = { vertical: 'middle', horizontal: 'left' };
    sheet.getRow(1).height = 26;

    const headerRow = sheet.getRow(3);
    headerRow.values = ['作成日時', '項目名', '数量', 'メモ'];
    headerRow.font = { bold: true };
    headerRow.eachCell((cell) => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFE8EEF5' }
      };
      cell.border = {
        top: { style: 'thin' },
        bottom: { style: 'thin' },
        left: { style: 'thin' },
        right: { style: 'thin' }
      };
    });

    const dataRow = sheet.getRow(4);
    const nowText = new Date().toLocaleString('ja-JP', { timeZone: 'Asia/Tokyo' });
    dataRow.values = [nowText, itemName, Number.isNaN(quantity) ? 1 : quantity, note];
    dataRow.eachCell((cell) => {
      cell.border = {
        top: { style: 'thin' },
        bottom: { style: 'thin' },
        left: { style: 'thin' },
        right: { style: 'thin' }
      };
    });

    sheet.columns = [
      { width: 22 },
      { width: 26 },
      { width: 12 },
      { width: 32 }
    ];

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      'attachment; filename="generated.xlsx"'
    );

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error(err);
    res.status(500).send('Excelファイルの生成中にエラーが発生しました。');
  }
});

app.listen(PORT, () => {
  console.log(`Server running on http://localhost:${PORT}`);
});
