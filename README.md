# Google Drive 資料夾檔案報表產生器

這是一個 Python 腳本，用於自動讀取指定的 Google Drive 資料夾中的所有檔案，並將檔案清單、根據檔名解析的組別以及檔案連結匯出成一個 Excel 檔案。

## 功能

- **自動授權**：首次執行時會自動引導使用者完成 Google 帳號授權，並儲存憑證供後續使用。
- **讀取檔案清單**：遞迴讀取指定 Google Drive 資料夾內的所有檔案。
- **解析組別**：根據檔案名稱的格式（例如 `前綴_組別_後綴.pdf`）自動提取組別名稱。
- **匯出 Excel**：將結果（檔案名稱、組別、Google Drive 連結、分數）儲存為 `.xlsx` 格式的 Excel 報表，方便後續處理。

## 事前準備

在執行此腳本前，您需要：

1.  **一個 Google 帳號**。
2.  **啟用 Google Drive API**：
    - 前往 [Google Cloud Console](https://console.cloud.google.com/)。
    - 建立一個新專案。
    - 在「API 和服務」儀表板中，點擊「啟用 API 與服務」。
    - 搜尋「Google Drive API」並啟用它。
3.  **下載憑證**：
    - 在「API 和服務」中，前往「憑證」頁面。
    - 建立一個「OAuth 2.0 用戶端 ID」，應用程式類型選擇「電腦版應用程式」。
    - 建立後，下載 JSON 檔案，並將其重新命名為 `credentials.json`。
    - **請將 `credentials.json` 檔案與 `main.py` 放在同一個資料夾中。**

## 安裝

本專案需要安裝一些 Python 套件。建議您使用虛擬環境。

```bash
pip install pandas google-api-python-client google-auth-oauthlib openpyxl
```

## 使用方式

1.  **設定資料夾 ID**：
    - 用文字編輯器打開 `main.py` 檔案。
    - 找到 `FOLDER_ID` 這個變數。
    - 將您想讀取的 Google Drive 資料夾 ID 貼到引號中。
      ```python
      # 如何取得資料夾 ID？
      # - 在瀏覽器中打開您的 Google Drive 資料夾。
      # - 查看網址列，ID 是 'folders/' 後面的那串文字。
      # - 例如：https://drive.google.com/drive/folders/1a2b3c4d5e6f7g8h9i0j -> ID 就是 '1a2b3c4d5e6f7g8h9i0j'
      FOLDER_ID = '在這裡貼上您的資料夾ID' 
      ```

2.  **執行腳本**：
    - 打開終端機 (Command Prompt, Terminal, PowerShell)。
    - 切換到專案所在的目錄。
    - 執行以下指令：
      ```bash
      python main.py
      ```

3.  **進行授權 (僅限首次執行)**：
    - 執行後，您的瀏覽器會自動打開一個 Google 登入頁面。
    - 請登入您的 Google 帳號，並授權此應用程式存取您的 Google Drive 檔案（此腳本只會進行讀取，不會修改任何檔案）。
    - 授權成功後，程式會自動在資料夾中建立一個 `token.json` 檔案，用於記錄您的授權資訊，下次執行時就不需要再重複授權。

## 輸出

- 腳本執行完畢後，會在同一個資料夾中產生一個名為 `ngo_report.xlsx` 的 Excel 檔案。
- 檔案包含以下欄位：`檔案名稱`, `組別`, `Google Drive 連結`, `分數`。

**注意**：`組別` 欄位是從檔案名稱中解析而來。腳本會以底線 `_` 作為分隔符，並取第二個部分作為組別名稱。請確保您的檔案命名符合 `xxxx_組別名稱_xxxx.pdf` 的格式。
