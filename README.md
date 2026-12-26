# SheetScopeBerth

[配布ZIPをダウンロード](./SheetScopeBerth-v1.0.zip)。GitHubの「Code → Download ZIP」ではなく、この配布ZIPを使ってください。


**XLSXのタブ順だけを変え、シート局所の名前付き範囲、式の参照先、アクティブシートを厳密に維持するオフラインCLI。**

English（配布ZIP内: README.en.md） · MIT · 実測（配布ZIP内: docs/RESULTS.md） · 一次資料・既存手段（配布ZIP内: docs/SOURCES.md）

実Calc再計算の比較（配布ZIP内: examples/overview.png）

XLSX内のsheet一覧だけを並べ替えると、localSheetIdという位置索引が古いまま残り、同じ数式が異なる名前定義を使う危険があります。合成3シートの旧順Red/Blue/Greenで各値13/27/41、素朴にGreen/Red/Blueへ変えると実Calcでは13/27/41が新順へ誤割当てされ、active tabも変わりました。正規再写像では各シート固有の41/13/27、active=Blueを維持。本ツールは利用者の全タブ置換を受取り、位置索引だけ整合させます。Excelの通常のドラッグ移動が壊れているという主張ではありません。

## 使用

Python 3、lxml、openpyxl、LibreOffice Calc（soffice CLI）が必要。再現スクリプトはXlsxWriter/Pillowも使用。オフライン、API・課金不要。

    python3 sheet_scope.py examples/native/openpyxl/source.xlsx examples/native/openpyxl/order.json new-output

order.jsonに厳密な元SHA-256と全シート名の新順orderを指定（配布order.json参照）。新規出力先のみ。VERIFIED時reordered.xlsx、UNCHANGEDは完全同順のため書出し不要。HOLD/HOLD_NATIVEは候補なし。--model-only はMODEL_READYレポートのみでXLSXを書きません。receipt.jsonに参照、名前scope、実Calc値、部品ハッシュ等を記録します。

## 同値条件

- 同一Transitional XLSX内の全て可視の通常ワークシートを1回ずつ明示置換。シート名、sheetId、関係ID、シートZIPパスは不変。元scopeをその不変identityで保持し、新位置へlocalSheetIdを置き換え。グローバル名は不変。同じ名前のローカル定義優先を維持。
- 単一workbook viewのactiveTab、firstSheetの位置索引も同じ元タブへ再写像。firstSheetがactiveTabより後ろになる計画はHOLD。シート選択グループは対応外。**firstSheetのXML上の同一性は保持しますが、Calc再保存は左端タブへスクロール値を正規化するため画面スクロール位置は保証しません。** activeTabは実Calcでも確認。
- 許可済み静的絶対矩形名、局所Print_Area（一矩形）、Print_Titles（行・列それぞれ最大一つ）も元シートownerを維持。数式は単純な名前、SUM(名前)、直接単一セル、SUM(静的矩形)のみ、参照先は整数リテラル/空欄。既存数式キャッシュがあれば厳密一致を要件とします。名前/セルのscope、全参照座標、整数結果を計算し元/結果で同一。3D・SHEET/INDIRECT等・動的名・共有/配列/一般式はHOLD。
- 変更対象はxl/workbook.xmlのみ、対応するdocProps/app.xmlにWorksheetsのタイトル配列がある場合はその前方部分も再配列。Named Ranges等の許可した後続タイトルは変更しません。その他全ZIP部品の内容byte一致（ZIP圧縮streamそのものの保持ではない）、workbook他要素を逆置換canonical XMLで検証。セル/数式/スタイル/シートXMLは一切変更しません。
- openpyxl独立読込でorder、scope、active、名前の実参照、数式を確認。実Calc元/結果を別途再計算・保存して全対応式整数値と名前scope/参照先、active/order、式の存在を比較。Calc再保存ファイルは検証用で、納品は元ZIP部品を保持した候補です。

## 実証

独立320冊（240 openpyxl/80 XlsxWriter、64非連番sheet/relationship ID例）、1,618シート、2,089局所名、1,506索引変更、11,326式値・参照座標厳密一致。257変更・63同順。全320再処理byte一致・逆置換scope一致、19反例HOLD。実Calcは2合成簿の各6シート・102数式・13名前を元/候補で全照合（値408件、名前52件）。素朴順替え対照の実値差とactive差も別記録。実測詳細はexamples/native/参照。

## 限界

既存全シート可視、単一view、非暗号・非マクロの通常XLSX。他図/グラフ/テーブル、共有式・3D/順序依存式、外部関係、未知メンバー/署名/保護、条件付き書式・入力規則、名前付き動的式・文字/日付/小数計算は対応外。最大16MiB圧縮、32MiB展開、32シート、40,000セル、参照範囲最大1,024セル。シート追加削除、他ブック移動、名前変更、一般のExcel再計算、全Excelアプリ互換、印刷/スクロールUI保証、サニタイズ/秘匿機能なし。元ブック保持。実照合アプリはLibreOffice Calc、Excel実機は未使用。

## 再検証

    bash tests/verify_release.sh proof-new

合成・独立オラクル・実Calcを再実行します。Calcの再保存には時間がかかることがあります。
