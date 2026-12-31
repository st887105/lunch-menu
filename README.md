# 車城國小｜午餐菜單

網頁：https://st887105.github.io/lunch-menu/

`index.html` 讀 `data/menus.json` 畫出菜單，所以換菜單時只更新資料，嵌入的網址不變。

## 每次收到新的菜單 Excel

1. 先檢查：`python3 tools/excel_to_menu.py 菜單.xlsx`（也吃 .xls、.ods，以及上傳後變成的 .xlsx.txt）
2. 看最後的「請確認」清單。菜名或數字有疑問就問學校，不要猜。
3. 寫入並產生圖片：`python3 tools/excel_to_menu.py 菜單.xlsx --write`
4. 把 `data/menus.json` 和新的 `images/*.png` 送上 `main`，在 `CHANGELOG.md` 記一行。
5. 打開網頁看新的月份，GitHub Pages 通常要等幾分鐘才換新。

程式會檢查：日期和星期、年份、營養數字和份數是否相符、月菜單和週食譜的菜名、公式錯誤、缺少的上課日。
同一個月再上傳一次會整個取代。

只取「月菜單」那張表。Excel 原檔有食材、採購量和廠商，不要放進這個公開的儲存庫。

需要：Python 3、openpyxl、weasyprint、poppler-utils（pdftoppm）、LibreOffice（.xls 才用到）、Noto Sans CJK 字型。
