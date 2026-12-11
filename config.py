"""設定。すべてここに書く（環境変数や .env は使わない）。変えたらアプリを再起動する。空文字は「その機能を使わない」"""

# ---- 起動（python app.py / python app.py serve のとき。flask run / waitress-serve では --port で指定） ----
PORT = 5000
THREADS = 8
DEBUG = False
SECRET_KEY = ""  # 空なら instance/secret_key.txt を自動生成

# ---- 管理者ログイン ----
ADMIN_ID = "admin"
ADMIN_PASSWORD = "adminpass"

# ---- ユーザーID照会: 社内 LDAP API（HTTP/JSON）。例 "http://ldap-api.local/employees/{id}"。{id} がなければ ?LDAP_API_ID_PARAM=ユーザーID を付けて GET ----
LDAP_API_URL = ""
LDAP_API_TOKEN = ""
LDAP_API_ID_PARAM = "employee_id"
LDAP_API_FIELD_ID = "employee_id"
LDAP_API_FIELD_NAME = "display_name"
LDAP_API_FIELD_EXISTS = "exists"
LDAP_API_TIMEOUT = 5

# ---- ユーザーID照会: LDAP サーバーへ直接（pip install ldap3 が必要。API があれば不要） ----
LDAP_SERVER = ""
LDAP_BIND_DN = ""
LDAP_BIND_PASSWORD = ""
LDAP_BASE_DN = ""
LDAP_ID_ATTR = "employeeID"
LDAP_NAME_ATTR = "displayName"

# ---- AI連携: 社内 Azure OpenAI の ChatGPT API（Responses API）。URL・API キー・モデル名は管理画面で設定する。temperature / top_p は送らない ----
OPENAI_REASONING_EFFORT = "low"  # "" なら送らない
OPENAI_MAX_OUTPUT_TOKENS = 4000
OPENAI_API_TIMEOUT = 90

# ---- メール送信（SMTP）: 「自動化したい業務の手順書を送る」を推進メンバーへメールで届ける ----
# ここの値は「初期値」で、管理 → メール設定 で保存すると上書きされる（画面で変えられるのはホスト・ポート・タイムアウト・差出人・文面・送り先・テスト送信モード）。
# 社内リレー（ポート25・暗号化なし・認証なし）が前提。暗号化と認証が要るサーバーのときだけ、SMTP_SECURITY / SMTP_USER / SMTP_PASSWORD をここに書く（画面には出さない）。
SMTP_HOST = ""
SMTP_PORT = 25
SMTP_SECURITY = "none"  # none / starttls / ssl
SMTP_USER = ""  # 認証が要るサーバーのときだけ
SMTP_PASSWORD = ""
SMTP_SENDER = ""  # 差出人アドレス（From）
SMTP_SENDER_NAME = ""  # 差出人の表示名。空ならポータル名
SMTP_TIMEOUT = 20
# 本文の冒頭に必ず入れる断り書き。{app} はポータル名に置き換わる。空にすると付けない
MAIL_BODY_HEADER = (
    "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
    "このメールは {app} が自動で作成・送信しています。\n"
    "このメールに返信しても、送信者には届かないことがあります。\n"
    "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
MAIL_SHOW_SENDER = True  # 本文に「送信者（ユーザーID）」の行を入れるか
MAIL_REQUEST_TO = ""  # 手順書の送り先（推進メンバー）。複数は ; か , で区切る
MAIL_MAX_ATTACH_MB = 10  # 手順書（添付）の合計の上限（MB）。メールでは約1.4倍になるので、メールサーバーの上限より小さくする
# True のあいだは実際には送らず、instance/mail_outbox に .eml で残す（既定）。本番の SMTP を設定して届くのを確かめてから False にする
SMTP_DRY_RUN = True
