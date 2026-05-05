# AI Fridge Food Assistant

這是一個家庭冰箱食材管理工具，會讀取食材清單、計算保存狀態，並透過 Gemini API 產生每日料理與保存建議。程式也支援將中文與越南文建議寄送到指定 email。

## 專案動機

我和老婆平常會一起買食物，但有時候食材放進冰箱後就忘記了，等想起來時已經過期，造成浪費，也增加每天煮飯前確認食材的麻煩。

所以我做了這個 AI 冰箱食材管理助手，把冰箱裡的食材、購買日期、到期日期和保存位置整理成資料表，讓程式每天自動檢查哪些食材快到期、哪些需要優先處理，再交給 AI 產生實用的料理與保存建議。

這個專案的目標不是取代人的食品安全判斷，而是幫助家庭更有系統地管理食材、減少浪費，並讓每天要煮什麼這件事變得更容易。

## 功能

- 讀取 Excel 或 CSV 食材清單
- 計算購買天數、剩餘保存天數與到期狀態
- 標記已過期、即將到期、需要優先處理的食材
- 使用 Gemini 產生每日冰箱建議
- 產生繁體中文建議，並翻譯成越南文
- 透過 iCloud SMTP 寄送 HTML email

## 專案結構

```txt
.
├── daily_check.py
├── sample_fridge_inventory.csv
├── requirements.txt
├── .env.example
├── .gitignore
└── README.md
```

## 安裝

```bash
pip install -r requirements.txt
```

## 設定

複製 `.env.example` 成 `.env`，再填入自己的 API key、email 與資料檔路徑。

```env
GEMINI_API_KEY=your_gemini_api_key_here
MODEL_ID=gemini-2.5-flash
INVENTORY_FILE=sample_fridge_inventory.csv
OUTPUT_FILE=today_suggestion.txt
ICLOUD_EMAIL=your_icloud_email@example.com
ICLOUD_PASSWORD=your_icloud_app_password
TO_EMAIL=receiver@example.com
TO_EMAIL_WIFE=receiver2@example.com
```

如果使用 Excel，預設檔名是 `fridge_inventory.xlsx`，工作表名稱是 `inventory`。也可以在 `.env` 用 `INVENTORY_FILE` 與 `SHEET_NAME` 指定。

## 食材欄位

食材資料需要包含以下欄位：

```txt
item_name,item_name_vn,category,quantity,unit,buy_date,expire_date,storage_type,location,note
```

日期格式建議使用 `YYYY-MM-DD`。

## 執行

```bash
python daily_check.py
```

執行後會產生 `today_suggestion.txt`，並依照 `.env` 設定寄出 email。

## 安全提醒

請不要把 `.env`、真實食材資料、email 密碼或 API key 上傳到公開 GitHub。這個專案已用 `.gitignore` 排除 `.env`、`*.xlsx` 和產出檔案。

AI 產生的食物保存與料理建議只供參考。實際食用前仍需確認氣味、外觀、黏滑、發霉與保存狀態。
