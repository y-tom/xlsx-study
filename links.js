const XlsxPopulate = require('xlsx-populate');

// 空のワークブックを作成する。
XlsxPopulate.fromBlankAsync().then(workbook => {

    // リンク先となる シート2 を作成。
    const sheet2 = workbook.addSheet('Sheet2'); // シート2 を作成
    sheet2.cell('A1').value("飛び先"); // シート2 の A1 セルにテキストを設定

    // A1 セルにリンクを設定します。
    workbook.sheet(0).cell('A1').value("リンクテキスト")
        .style({ fontColor: "0563c1", underline: true })
        .hyperlink("https://www.nicovideo.jp/");

    // A2 セルにリンクとツールチップを設定
    workbook.sheet(0).cell('A2').value("ニコニコ動画")
        .style({ fontColor: "0563c1", underline: true })
        .hyperlink({ hyperlink: "https://www.nicovideo.jp/", tooltip: "ニコニコ動画" });

    // A2 セルのリンク情報を取得
    const value = workbook.sheet(0).cell('A2').hyperlink(); // 'https://www.nicovideo.jp/' を返す。
    console.log(value); // 確認

    // メール送信のリンクを設定
    workbook.sheet(0).cell('A3').value("テストメールを送る")
        .hyperlink({ email: "メールアドレス@gmail.com", emailSubject: "xlsx-studyのテスト" });

    // シート 2 の A1 セルに飛ぶリンクを設定
    workbook.sheet(0).cell('A4').value("シート 2 の A1 セルに飛ぶ")
        .hyperlink("Sheet2!A1");

    // Excel ファイルの書き出し。
    return workbook.toFileAsync("./links.xlsx");
});
