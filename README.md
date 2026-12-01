# TDL 研發報告管理系統

從 RD & FAE V1 升級的 Flask 網站。員工可管理自己的工作報告，主管可查看部門資料、審核及下載 Excel。主管匯出包含客戶統計、依客戶類型、市場和執行狀態彙整的客戶分析，以及可供日後串接的客戶編號、專案編號與產品料號。業績欄位預留給後續 ERP 或業績資料匯入。

## macOS 本機啟動

使用 Python 3.11 或更新版本。將原始 Excel 放在私人資料夾，從本儲存庫目錄執行：

\`\`\`sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
export TDL_DATA_DIR="$HOME/tdl-private"
flask --app app init-db --source "$TDL_DATA_DIR/source.xlsx"
python app.py
\`\`\`

本機網址為 http://127.0.0.1:5000。首次匯入會在私人資料夾建立 SQLite 資料庫和「初始帳密.txt」。主管使用 admin，其餘帳號由工作表名稱建立。請個別交付初始密碼，登入後即可修改。已有 V1 資料庫可以直接沿用。

## 部署與 Google Drive

GitHub 管理程式碼。Flask 由支援 HTTPS 與 Docker 的主機執行。Google Drive 保留原始 Excel 和正式資料庫。正式伺服器啟動時會從 Drive 載入 SQLite，並在報告、審核或密碼寫入成功後更新 Drive。請使用一個執行個體，並在啟動新版前停止舊版，以免兩個執行個體同時寫入。

1. 在 Google Cloud 啟用 Drive API，建立 Desktop OAuth 用戶端。將下載的用戶端 JSON 放在私人目錄。
2. 在有瀏覽器的本機執行下面的命令。以擁有資料的 Google 帳號授權後，會建立私人 Drive 資料庫。授權範圍為 drive.file，僅供應用程式使用它建立或獲准使用的檔案。之後可從 Drive 網頁將 TDL.sqlite 移至存放原始 Excel 的私人資料夾。
3. 在主機的秘密設定中加入輸出檔內的 TDL_DRIVE_FILE_ID、TDL_DRIVE_CREDENTIALS 和一個新的 TDL_SECRET_KEY。Session 密鑰可用 python -c 'import secrets; print(secrets.token_hex(32))' 在本機產生。
4. 從此儲存庫建置 Dockerfile，以 HTTPS 發布並設定 /healthz 為健康檢查，PORT 由主機傳入。可選用 TDL_ALLOWED_HOST 固定上線的主機名稱。只有在主機確實使用一層可信、覆寫客戶端轉送標頭的代理時，才設定 TDL_TRUST_SSL_PROXY=1。
5. 驗證一般帳號只能查看自己的報告，主管能審核和下載報表，並驗證重啟後可從 Drive 載入最新資料。

\`\`\`sh
python provision_drive.py "$TDL_DATA_DIR/client_secret.json" "$TDL_DATA_DIR/rd.sqlite" "$TDL_DATA_DIR/.env.drive"
\`\`\`

原始 Excel、SQLite、初始密碼和 OAuth 憑證存放在私人位置。原 Excel 的嵌入圖片與特殊樣式仍保留於 Drive 上的原檔，網站匯入文字及欄位資料。
