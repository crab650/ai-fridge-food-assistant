import os
import json
import html as html_lib
from datetime import datetime
import pandas as pd
from dotenv import load_dotenv
from openai import OpenAI
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import time
from pathlib import Path
# =========================
# 1. 基本設定
# =========================

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")


def project_path(value):
    path = Path(value)
    if path.is_absolute():
        return path
    return BASE_DIR / path


INVENTORY_FILE = project_path(os.getenv("INVENTORY_FILE", "fridge_inventory.xlsx"))
SHEET_NAME = os.getenv("SHEET_NAME", "inventory")
OUTPUT_FILE = project_path(os.getenv("OUTPUT_FILE", "today_suggestion.txt"))

api_key = os.getenv("GEMINI_API_KEY")

client = OpenAI(
    api_key=api_key,
    base_url="https://generativelanguage.googleapis.com/v1beta/openai/"
)

MODEL_ID = os.getenv("MODEL_ID", "gemini-2.0-flash")



# =========================
# 2. 讀取 Excel
# =========================

def load_inventory():
    if not INVENTORY_FILE.exists():
        raise FileNotFoundError(f"找不到食材資料檔：{INVENTORY_FILE}")

    if INVENTORY_FILE.suffix.lower() == ".csv":
        df = pd.read_csv(INVENTORY_FILE)
    else:
        df = pd.read_excel(INVENTORY_FILE, sheet_name=SHEET_NAME)

    # 日期轉換
    df["buy_date"] = pd.to_datetime(df["buy_date"], errors="coerce")
    df["expire_date"] = pd.to_datetime(df["expire_date"], errors="coerce")

    # 數量為 0 的不分析
    df = df[df["quantity"].fillna(0) > 0]

    return df


# =========================
# 3. 計算保存狀態
# =========================

def analyze_inventory(df):
    today = pd.Timestamp(datetime.today().date())

    df["days_stored"] = (today - df["buy_date"]).dt.days
    df["days_left"] = (df["expire_date"] - today).dt.days

    def get_status(row):
        days_left = row["days_left"]

        if pd.isna(days_left):
            return "需檢查"

        if days_left < 0:
            return "已過期/需檢查"
        elif days_left <= 2:
            return "今天或明天優先吃"
        elif days_left <= 5:
            return "快到期"
        else:
            return "正常"

    df["status"] = df.apply(get_status, axis=1)

    return df


# =========================
# 4. 整理給大模型的資料
# =========================

def build_ai_payload(df):
    important_df = df[df["status"].isin([
        "已過期/需檢查",
        "今天或明天優先吃",
        "快到期"
    ])]

    normal_df = df[df["status"] == "正常"]

    important_items = important_df[
        [
            "item_name",
            "category",
            "item_name_vn",
            "quantity",
            "unit",
            "buy_date",
            "expire_date",
            "storage_type",
            "location",
            "days_stored",
            "days_left",
            "status",
            "note"
        ]
    ].copy()

    normal_items = normal_df[
        [
            "item_name",
             "item_name_vn",
            "category",
            "quantity",
            "unit",
            "storage_type",
            "days_left"
        ]
    ].copy()

    # 日期轉字串，避免 JSON 不能處理 Timestamp
    for col in ["buy_date", "expire_date"]:
        if col in important_items.columns:
            important_items[col] = important_items[col].dt.strftime("%Y-%m-%d")

    payload = {
        "today": datetime.today().strftime("%Y-%m-%d"),
        "important_items": important_items.fillna("").to_dict(orient="records"),
        "normal_items": normal_items.fillna("").to_dict(orient="records")
    }

    return payload

def build_html_email(payload, suggestion, language="zh"):
    def esc(value):
        if value is None:
            return ""
        if pd.isna(value):
            return ""
        return html_lib.escape(str(value), quote=True)

    if language == "vi":
        labels = {
            "title": "Gợi ý tủ lạnh hôm nay",
            "priority": "1. Thực phẩm cần ưu tiên xử lý",
            "ai_suggestion": "2. Gợi ý món ăn và bảo quản từ AI",
            "normal": "3. Thực phẩm còn có thể bảo quản",
            "item": "Thực phẩm",
            "category": "Nhóm",
            "quantity": "Số lượng",
            "expire_date": "Ngày hết hạn",
            "days_left": "Số ngày còn lại",
            "status": "Tình trạng",
            "note": "Ghi chú",
            "storage_type": "Cách bảo quản",
            "footer": "Email này được tạo tự động bởi hệ thống quản lý tủ lạnh gia đình. Vẫn cần kiểm tra mùi, màu sắc, độ nhớt và tình trạng mốc trước khi ăn."
        }
    else:
        labels = {
            "title": "今日冰箱建議",
            "priority": "一、需要優先處理的食材",
            "ai_suggestion": "二、AI 料理與保存建議",
            "normal": "三、目前仍可保存的食材",
            "item": "食材",
            "category": "分類",
            "quantity": "數量",
            "expire_date": "到期日",
            "days_left": "剩餘天數",
            "status": "狀態",
            "note": "備註",
            "storage_type": "保存方式",
            "footer": "本信件由家庭冰箱管理系統自動產生。食品安全仍需依實際氣味、外觀、黏滑、發霉狀態判斷。"
        }

    important_rows = ""

    for item in payload["important_items"]:
        if language == "vi":
            display_name = esc(item.get("item_name_vn") or item.get("item_name", ""))
        else:
            display_name = esc(item.get("item_name", ""))

        important_rows += f"""
        <tr>
            <td>{display_name}</td>
            <td>{esc(item.get("category", ""))}</td>
            <td>{esc(item.get("quantity", ""))} {esc(item.get("unit", ""))}</td>
            <td>{esc(item.get("expire_date", ""))}</td>
            <td>{esc(item.get("days_left", ""))}</td>
            <td>{esc(item.get("status", ""))}</td>
            <td>{esc(item.get("note", ""))}</td>
        </tr>
        """

    normal_rows = ""

    for item in payload["normal_items"]:
        if language == "vi":
            display_name = esc(item.get("item_name_vn") or item.get("item_name", ""))
        else:
            display_name = esc(item.get("item_name", ""))

        normal_rows += f"""
        <tr>
            <td>{display_name}</td>
            <td>{esc(item.get("category", ""))}</td>
            <td>{esc(item.get("quantity", ""))} {esc(item.get("unit", ""))}</td>
            <td>{esc(item.get("storage_type", ""))}</td>
            <td>{esc(item.get("days_left", ""))}</td>
        </tr>
        """

    suggestion_html = esc(suggestion).replace("\n", "<br>")

    html = f"""
    <html>
    <body style="font-family: Arial, 'Microsoft JhengHei', sans-serif; color:#333; line-height:1.6;">
        <h2 style="color:#2c7a4b;">{labels["title"]} - {payload["today"]}</h2>

        <h3 style="color:#c0392b;">{labels["priority"]}</h3>
        <table border="1" cellspacing="0" cellpadding="8" style="border-collapse:collapse; width:100%; font-size:14px;">
            <thead style="background-color:#f8d7da;">
                <tr>
                    <th>{labels["item"]}</th>
                    <th>{labels["category"]}</th>
                    <th>{labels["quantity"]}</th>
                    <th>{labels["expire_date"]}</th>
                    <th>{labels["days_left"]}</th>
                    <th>{labels["status"]}</th>
                    <th>{labels["note"]}</th>
                </tr>
            </thead>
            <tbody>
                {important_rows}
            </tbody>
        </table>

        <h3 style="color:#2980b9; margin-top:24px;">{labels["ai_suggestion"]}</h3>
        <div style="background-color:#f4f6f7; padding:15px; border-radius:8px;">
            {suggestion_html}
        </div>

        <h3 style="color:#27ae60; margin-top:24px;">{labels["normal"]}</h3>
        <table border="1" cellspacing="0" cellpadding="8" style="border-collapse:collapse; width:100%; font-size:14px;">
            <thead style="background-color:#d4edda;">
                <tr>
                    <th>{labels["item"]}</th>
                    <th>{labels["category"]}</th>
                    <th>{labels["quantity"]}</th>
                    <th>{labels["storage_type"]}</th>
                    <th>{labels["days_left"]}</th>
                </tr>
            </thead>
            <tbody>
                {normal_rows}
            </tbody>
        </table>

        <p style="font-size:12px; color:#888; margin-top:24px;">
            {labels["footer"]}
        </p>
    </body>
    </html>
    """

    return html

def send_email(subject, html_body, to_email):
    email = os.getenv("ICLOUD_EMAIL")
    password = os.getenv("ICLOUD_PASSWORD")

    if not email or not password or not to_email:
        print("❌ Email 設定沒有讀到，請檢查 .env")
        return

    msg = MIMEMultipart("alternative")
    msg["From"] = email
    msg["To"] = to_email
    msg["Subject"] = subject

    msg.attach(MIMEText(html_body, "html", "utf-8"))

    try:
        server = smtplib.SMTP("smtp.mail.me.com", 587)
        server.starttls()
        server.login(email, password)
        server.sendmail(email, to_email, msg.as_string())
        server.quit()

        print(f"✅ 寄信成功：{to_email}")

    except Exception as e:
        print("❌ 寄信失敗：", e)


def translate_to_vietnamese(chinese_text, max_retries=3):
    prompt = f"""
請將以下中文冰箱食材建議翻譯成自然、簡單、生活化的越南文。

要求：
- 不要新增新的食品安全判斷。
- 不要改變原本意思。
- 語氣要像家庭日常提醒，不要太正式。
- 保留清楚的段落結構。

中文內容如下：
{chinese_text}
"""

    for attempt in range(1, max_retries + 1):
        try:
            response = client.chat.completions.create(
                model=MODEL_ID,
                messages=[
                    {"role": "system", "content": "Bạn là trợ lý dịch thuật tiếng Việt tự nhiên và dễ hiểu."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.2
            )

            return response.choices[0].message.content

        except Exception as e:
            print(f"越南文翻譯失敗，第 {attempt} 次：{e}")

            if attempt < max_retries:
                wait_seconds = attempt * 10
                print(f"等待 {wait_seconds} 秒後重試翻譯...")
                time.sleep(wait_seconds)
            else:
                return "Gemini API hiện đang bận, chưa thể tạo bản tiếng Việt. Vui lòng thử lại sau."

# =========================
# 5. 呼叫 Gemini
# =========================

def ask_gemini(payload, max_retries=3):
    prompt = f"""
你是家庭冰箱與食材管理助手。

請根據以下食材資料，幫我產生「今日食材處理建議」。

今天日期：{payload["today"]}

重點食材資料：
{json.dumps(payload["important_items"], ensure_ascii=False, indent=2)}

其他正常食材：
{json.dumps(payload["normal_items"], ensure_ascii=False, indent=2)}

請用繁體中文回答，格式如下：
(如果適合用表格顯示，請使用 HTML table 呈現)
# 今日冰箱建議 

## 1. 今天優先吃
## 2. 需要檢查是否變質
## 3. 早餐料理建議
## 4. 晚餐料理建議
## 5. 懷孕婦女建議料理
## 6. 食物保存建議
## 7. 這些食物是二個成人吃一個星期，每天二餐早餐跟晚餐，食物是否過量評估，避免造成浪費
## 8. 評估如果要購買下週 4 天的食材，早晚餐分別應該購買哪些


要求：
- 不要誇大食品安全判斷。
- 已過期不代表一定壞，但要提醒檢查。
- 回答要簡單實用。
"""

    for attempt in range(1, max_retries + 1):
        try:
            response = client.chat.completions.create(
                model=MODEL_ID,
                messages=[
                    {"role": "system", "content": "你是實用、謹慎的家庭食材管理助手。"},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.3
            )

            return response.choices[0].message.content

        except Exception as e:
            print(f"Gemini 呼叫失敗，第 {attempt} 次：{e}")

            if attempt < max_retries:
                wait_seconds = attempt * 10
                print(f"等待 {wait_seconds} 秒後重試...")
                time.sleep(wait_seconds)
            else:
                return f"""
# 今日冰箱建議

Gemini API 目前忙碌或暫時無法使用。

錯誤訊息：
{e}

請稍後重新執行 daily_check.py。
"""

# =========================
# 6. 主程式
# =========================

def main():
    df = load_inventory()
    df = analyze_inventory(df)

    payload = build_ai_payload(df)
    suggestion = ask_gemini(payload)

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        f.write(suggestion)

    print("已產生今日冰箱建議：", OUTPUT_FILE)
    print()
    print(suggestion)

    # 寄中文信給自己
    to_email = os.getenv("TO_EMAIL")
    subject_zh = f"今日冰箱建議 - {payload['today']}"   
    html_body_zh = build_html_email(payload, suggestion, language="zh")
    send_email(subject_zh, html_body_zh, to_email)

    # 產生越南文建議
    vietnamese_suggestion = translate_to_vietnamese(suggestion)

    # 寄越南文信給老婆
    to_email_wife = os.getenv("TO_EMAIL_WIFE")
    subject_vi = f"Gợi ý tủ lạnh hôm nay - {payload['today']}"
    html_body_vi = build_html_email(payload, vietnamese_suggestion, language="vi")
    send_email(subject_vi, html_body_vi, to_email_wife)




if __name__ == "__main__":
    main()
