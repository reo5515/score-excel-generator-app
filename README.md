# score-excel-generator-app
Node.js（Express）と xlsx-populate を用いて、Webフォームから入力された科目・点数データをもとにExcelファイル（.xlsx）を自動生成・ダウンロードできるサーバーサイドWebアプリケーションです。サーバー側で入力データの集計（合計・平均）や書式設定（太字・背景色・罫線・数値フォーマット・列幅調整）を行い、動的にワークブックを生成して返却します。大学の演習課題として作成したサンプルアプリです。
 .gitignore
node_modules/
*.xlsx
package.json
{
  "name": "score-excel-generator-app",
  "version": "1.0.0",
  "description": "Server-side web application that generates an Excel file using xlsx-populate",
  "main": "server.js",
  "scripts": {
    "start": "node server.js"
  },
  "dependencies": {
    "express": "^4.21.0",
    "xlsx-populate": "^1.21.0"
  }
}
server.js
const express = require('express');
const XlsxPopulate = require('xlsx-populate');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.urlencoded({ extended: true }));

app.get('/', (req, res) => {
  res.send(`
    <!DOCTYPE html>
    <html lang="ja">
    <head>
      <meta charset="UTF-8">
      <title>成績Excel自動生成アプリ</title>
      <style>
        body { font-family: sans-serif; max-width: 640px; margin: 40px auto; padding: 0 16px; }
        table { width: 100%; border-collapse: collapse; margin-bottom: 16px; }
        th, td { border: 1px solid #ccc; padding: 8px; text-align: left; }
        input[type="text"], input[type="number"] { width: 100%; box-sizing: border-box; padding: 6px; }
        button { padding: 10px 18px; font-size: 15px; cursor: pointer; }
      </style>
    </head>
    <body>
      <h1>成績Excel自動生成アプリ</h1>
      <p>科目と点数を入力すると、集計とスタイルが適用されたExcelファイルを生成します。</p>
      <form action="/generate" method="POST">
        <table>
          <thead>
            <tr>
              <th>科目名</th>
              <th>点数</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td><input type="text" name="subject" value="Webアプリケーション" required></td>
              <td><input type="number" name="score" value="88" min="0" max="100" required></td>
            </tr>
            <tr>
              <td><input type="text" name="subject" value="データベース" required></td>
              <td><input type="number" name="score" value="92" min="0" max="100" required></td>
            </tr>
            <tr>
              <td><input type="text" name="subject" value="情報セキュリティ" required></td>
              <td><input type="number" name="score" value="79" min="0" max="100" required></td>
            </tr>
          </tbody>
        </table>
        <button type="submit">Excelを生成してダウンロード</button>
      </form>
    </body>
    </html>
  `);
});

app.post('/generate', async (req, res) => {
  try {
    const subjects = Array.isArray(req.body.subject) ? req.body.subject : [req.body.subject];
    const rawScores = Array.isArray(req.body.score) ? req.body.score : [req.body.score];

    const rows = subjects
      .map((sub, idx) => ({
        subject: String(sub || '').trim(),
        score: Number(rawScores[idx])
      }))
      .filter(item => item.subject !== '' && !Number.isNaN(item.score));

    if (rows.length === 0) {
      return res.status(400).send('有効な科目と点数を入力してください。');
    }

    const workbook = await XlsxPopulate.fromBlankAsync();
    const sheet = workbook.sheet(0);
    sheet.name('成績表');

    sheet.cell('A1').value('科目別 得点一覧').style({ bold: true, fontSize: 14 });
    sheet.cell('A3').value('科目名').style({ bold: true, fill: 'd9e1f2', border: true });
    sheet.cell('B3').value('点数').style({ bold: true, fill: 'd9e1f2', border: true, horizontalAlignment: 'right' });

    let currentRow = 4;
    for (const item of rows) {
      sheet.cell(`A${currentRow}`).value(item.subject).style({ border: true });
      sheet.cell(`B${currentRow}`)
        .value(item.score)
        .style({ border: true, numberFormat: '0', horizontalAlignment: 'right' });
      currentRow++;
    }

    const total = rows.reduce((sum, item) => sum + item.score, 0);
    const average = total / rows.length;

    sheet.cell(`A${currentRow}`).value('合計').style({ bold: true, fill: 'f2f2f2', border: true });
    sheet.cell(`B${currentRow}`)
      .value(total)
      .style({ bold: true, fill: 'f2f2f2', border: true, numberFormat: '0', horizontalAlignment: 'right' });

    currentRow++;
    sheet.cell(`A${currentRow}`).value('平均').style({ bold: true, fill: 'f2f2f2', border: true });
    sheet.cell(`B${currentRow}`)
      .value(average)
      .style({ bold: true, fill: 'f2f2f2', border: true, numberFormat: '0.0', horizontalAlignment: 'right' });

    sheet.column('A').width(28);
    sheet.column('B').width(14);

    const buffer = await workbook.outputAsync();

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="scores.xlsx"');
    res.send(Buffer.from(buffer));
  } catch (err) {
    console.error(err);
    res.status(500).send('Excelファイルの生成中にエラーが発生しました。');
  }
});

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});
