# MJO V1 測試版
獨立分支，不修改 main。Code.gs 為 Apps Script 原型；index.html 為獨立前端。部署前先建立獨立 Apps Script 專案、確認試算表權限，貼入 Code.gs，部署測試 Web App，將測試 URL 填入 index.html 的 API。預設 publish_enabled=FALSE，show_names=FALSE。只有核對後的團員及正常場次會輸出。勿公開私人資料。

尚未完成：原始表單欄位映射、請假自動匯入去重、財務唯讀同步、續團欄位、實際出席統計、同日團練結束判斷、原版樣式整合、端到端測試。未繳費不得影響團籍。正式切換前須取得同意。不得修改原始財務或請假表。測試分支未部署。