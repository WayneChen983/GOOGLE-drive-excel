import os
import pandas as pd
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# -- 設定 --
# 1. 將您想處理的 Google Drive 資料夾 ID 貼在下方
#    如何取得資料夾 ID？
#    - 在瀏覽器中打開您的 Google Drive 資料夾。
#    - 查看網址列，ID 是 'folders/' 後面的那串文字。
#    - 例如：https://drive.google.com/drive/folders/1a2b3c4d5e6f7g8h9i0j -> ID 就是 '1a2b3c4d5e6f7g8h9i0j'
FOLDER_ID = '1VPpEJ7MQ4VxRm1ombIg7KBnftg96PODq'

# 2. Google API 憑證檔案的名稱。請確保您從 Google Cloud 下載的檔案名稱與此相符。
CREDENTIALS_FILE = 'credentials.json'

# 3. 輸出的 Excel 檔案名稱
OUTPUT_EXCEL_FILE = 'ngo_report.xlsx'

# Google Drive API 的權限範圍，'readonly' 表示腳本只會讀取檔案資訊，不會修改任何東西。
SCOPES = ['https://www.googleapis.com/auth/drive.readonly']

def authenticate_google_drive():
    """處理 Google Drive API 的使用者授權"""
    creds = None
    # 程式會尋找一個名為 token.json 的檔案，它儲存了使用者的存取權杖。
    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)
    
    # 如果沒有可用的 (或過期的) 憑證，讓使用者登入。
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            # 第一次執行時，會需要 credentials.json 檔案
            if not os.path.exists(CREDENTIALS_FILE):
                print(f"錯誤：找不到憑證檔案 '{CREDENTIALS_FILE}'。")
                print("請從 Google Cloud Console 下載您的 OAuth 2.0 憑證，並將其命名為 'credentials.json' 後放在同一個資料夾中。")
                return None
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
            creds = flow.run_local_server(port=0)
        
        # 儲存憑證供下次執行使用
        with open('token.json', 'w') as token:
            token.write(creds.to_json())
    return creds

def get_files_from_folder(service, folder_id):
    """從指定的資料夾中獲取所有 PDF 檔案的列表"""
    files_list = []
    page_token = None
    try:
        while True:
            response = service.files().list(
                q=f"'{folder_id}' in parents and trashed=false",
                spaces='drive',
                fields='nextPageToken, files(id, name, webViewLink)',
                pageToken=page_token
            ).execute()
            
            files_list.extend(response.get('files', []))
            page_token = response.get('nextPageToken', None)
            if page_token is None:
                break
        return files_list
    except HttpError as error:
        print(f"發生錯誤: {error}")
        if "File not found" in str(error):
            print(f"請確認您的資料夾 ID '{folder_id}' 是否正確。")
        return None

def main():
    """主執行函數"""
    # 檢查 FOLDER_ID 是否為空或仍為預設值
    if not FOLDER_ID or FOLDER_ID == '請在這裡貼上您的資料夾ID':
        print("錯誤：請在腳本頂部設定您的 Google Drive FOLDER_ID。")
        return

    print("正在進行 Google 帳號授權...")
    creds = authenticate_google_drive()
    if not creds:
        print("授權失敗，程式結束。")
        return

    print("授權成功！正在連接 Google Drive API...")
    service = build('drive', 'v3', credentials=creds)

    print(f"正在從資料夾 ID '{FOLDER_ID}' 讀取檔案列表...")
    files = get_files_from_folder(service, FOLDER_ID)

    if files is None:
        print("無法獲取檔案列表，程式結束。")
        return

    if not files:
        print("在指定的資料夾中找不到任何檔案。")
        return

    print(f"成功找到 {len(files)} 個檔案。")
    
    # 準備寫入 Excel 的資料
    data = []
    for item in files:
        file_name = item['name']
        file_link = item['webViewLink']
        
        # 提取組別：先移除副檔名，再用 '_' 分割，取第二個元素
        try:
            # 移除副檔名
            name_without_ext = os.path.splitext(file_name)[0]
            # 將全形底線替換為半形，以統一格式
            normalized_name = name_without_ext.replace('＿', '_')
            # 分割並取得組別
            parts = normalized_name.split('_')
            if len(parts) > 1:
                group_name = parts[1]
            else:
                group_name = "無法解析"
        except Exception:
            group_name = "無法解析" # 如果檔名格式不符，標記出來

        data.append([file_name, group_name, file_link, ""]) # 為「分數」欄位新增一個空值
        print(f"  - 檔案: {file_name}, 組別: {group_name}")

    # 使用 pandas 建立 DataFrame 並儲存為 Excel
    df = pd.DataFrame(data, columns=['檔案名稱', '組別', 'Google Drive 連結', '分數'])
    df.to_excel(OUTPUT_EXCEL_FILE, index=False)

    print(f"\n處理完成！已將結果儲存至 '{OUTPUT_EXCEL_FILE}'。")

if __name__ == '__main__':
    main()
