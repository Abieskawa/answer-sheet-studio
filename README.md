# Answer Sheet Studio (純網頁免安裝版)

免安裝、免伺服器、純前端執行的答案卡讀卡與試題分析系統。

## 🌟 特點
- **零環境依賴**：完全無需安裝 Python、Node.js 或任何資料庫。
- **高隱私與安全**：所有辨識（OpenCV.js）、報表計算（SheetJS）與 PDF 渲染（PDF.js / pdf-lib）均在瀏覽器本機記憶體完成，學生個資與成績絕不上傳雲端。
- **雙擊即用**：直接用 Chrome / Edge 雙擊打開即可使用。

## 📂 核心檔案架構
- `雙擊開啟_免安裝掃描讀卡程式.html`：免安裝主入口（答案卡/答案卷範本下載、掃描辨識上傳、本地快取儲存）。
- `result_charts.html`：成績與試題分析圖表結果頁（作答矩陣、正答率/鑑別度/空白率折線圖、成績分佈圖、全套 Excel/PDF 報表匯出）。
- `app/static/style.css`：主入口頁面樣式。
- `app/static/js/omr_engine.js`：純前端 OpenCV 讀卡辨識核心演算法（座號盲區修復、四角補償、多選動態門檻）。
- `app/static/js/pdf_generator.js`：A4 答案卡 PDF 高解析度繪製生成邏輯。
- `DEV_PROGRESS_MEMO.md`：詳細開發進度、演算法設計與實測修復紀錄。

## 🚀 使用方式
1. 直接用瀏覽器開啟 `雙擊開啟_免安裝掃描讀卡程式.html`。
2. 下載答案卡 PDF 並印製劃記。
3. 匯入掃描 PDF 與答案檔 Excel，系統將自動進行讀卡辨識並呈現分析圖表。
