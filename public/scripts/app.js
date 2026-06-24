// 名前空間のエイリアス名
const spreadNS = GC.Spread.Sheets;
const pivotdNS = GC.Spread.Pivot;

// ライセンスキーとカルチャの設定
// spreadNS.LicenseKey = 'ここにSpreadJSのライセンスキーを設定します';
GC.Spread.Common.CultureManager.culture("ja-jp");

document.addEventListener("DOMContentLoaded", () => {
  // SpreadJSの生成
  const spread = new spreadNS.Workbook("ss", { sheetCount: 2 });
  spread.options.allowDynamicArray = true;
  spread.options.tabStripRatio = 0.8;
  injectAI(spread);
  initSheet(spread);

  // クリップボードにテスト用文字列を設定
  document.getElementById("test1").addEventListener("click", (e) => {
    const test1 = "期間とカテゴリ別の売上推移";
    navigator.clipboard.writeText(test1);
  });

  document.getElementById("test2").addEventListener("click", (e) => {
    const test2 = "売上高の増加率が一番高い製品カテゴリは？";
    navigator.clipboard.writeText(test2);
  });
});

// ワークシートの初期化
const initSheet = (spread) => {
  // ワークシートの基本設定
  const sheet0 = spread.getSheet(0);
  sheet0.name("PivotLayout");
  sheet0.defaults.colWidth = 120;

  const sheet1 = spread.getSheet(1);
  sheet1.name("DataSource");
  sheet1.defaults.colWidth = 120;
  sheet1.getRange(-1, 3).formatter("#,##0");

  // テーブルの作成
  const table = sheet1.tables.addFromDataSource("table", 0, 0, data);
  table.style(GC.Spread.Sheets.Tables.TableThemes["none"]);

  const pivotTable = sheet0.pivotTables.add(
    "pivotTable",
    "table",
    0,
    0,
    pivotdNS.PivotTableLayoutType.outline,
    pivotdNS.PivotTableThemes.light8
  );

  // ピボットパネルの作成
  const panel = new pivotdNS.PivotPanel(
    "pivotPanel",
    pivotTable,
    document.getElementById("panel")
  );
}

// AIリクエストをサーバーを経由してAIサービスに送信
const serverCallback = async (requestBody) => {
  const response = await fetch("/api/queryAI", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(requestBody),
  });
  if (!response.ok) {
    throw new Error(`HTTP error! status: ${response.status}`);
  }
  return response;
};

const injectAI = (spread) => {
  spread.injectAI(serverCallback);
}