#!/bin/bash
# EPBrowser 匯出檔 → Mac mini（launchd com.bob.epb-export-sync 監看資料夾觸發）
# 匯出檔存到 ~/Downloads/EPB匯出（捷徑）＝ ~/工具中心/匯入/EPB匯出；家裡走區網，外面走 Tailscale。
# 同步完由 mini 用它自己的盲測 webhook 推 Discord（筆電不放 webhook）。
DIR="$HOME/工具中心/匯入/EPB匯出"
LOG_DIR="$HOME/工具中心/輸出/EPB匯出同步"
mkdir -p "$LOG_DIR"
exec >>"$LOG_DIR/sync.log" 2>&1
DL="$HOME/Downloads"

# 監看家目錄後每 30 秒就被觸發（~ 一直有程式寫檔）：沒有比上次成功同步更新的匯出檔就直接結束、不寫 log
STAMP="$LOG_DIR/.last_ok"
if [ -e "$STAMP" ] && [ -z "$( { find "$DIR" -maxdepth 1 -name '*.xlsx' ! -name '~$*' -newer "$STAMP"
                               find "$DL" "$HOME" -maxdepth 1 -name '銷售分析作業*.xlsx' -newer "$STAMP"; } | head -1)" ]; then
  exit 0
fi
echo "== $(date '+%F %T')"

# 等檔案寫完：xlsx 總大小 10 秒內不變（最多等 10 分鐘）；Downloads／家目錄根目錄的「銷售分析作業*.xlsx」一起算
# 家目錄：重開機後 EPBrowser 存檔對話框會跑回 ~（11/29 兩份存到 ~ 沒同步）
prev=""
for _ in $(seq 1 60); do
  cur=$( { find "$DIR" -maxdepth 1 -name '*.xlsx' ! -name '~$*'; find "$DL" "$HOME" -maxdepth 1 -name '銷售分析作業*.xlsx'; } \
        | while read -r f; do stat -f %z "$f"; done 2>/dev/null | awk '{s+=$1} END{print s+0}')
  [ "$cur" = "$prev" ] && break
  prev=$cur
  sleep 10
done

touch "$STAMP.new"                       # 同步開始前的時間：同步途中才存的檔下次還會被當成新檔

# 存到 Downloads／家目錄根目錄的匯出檔（EPBrowser 預設檔名）自動搬進匯出資料夾
# 只搬 2 小時內存的檔：Downloads 裡以前測試匯出的舊檔不要搬（11/18 把 11/17 下午兩份舊檔搬進去了）
find "$DL" "$HOME" -maxdepth 1 -name '銷售分析作業*.xlsx' -mmin -120 | while read -r f; do
  mv -n "$f" "$DIR/"                     # macOS mv -n 撞名時不搬但也回 0，所以看原檔還在不在
  [ -e "$f" ] && echo "沒搬（匯出資料夾已有同名檔）：$(basename "$f")" || echo "搬進匯出資料夾：$(basename "$f")"
done

SSH="ssh -o ConnectTimeout=8 -o BatchMode=yes -o HostKeyAlias=HdeMac-mini.local"
NOTIFY='import json,sys,urllib.request,pathlib
u=pathlib.Path("~/.config/studioa/mail_digest_discord_webhook.txt").expanduser().read_text().strip()
urllib.request.urlopen(urllib.request.Request(u,data=json.dumps({"content":sys.argv[1]}).encode(),headers={"Content-Type":"application/json","User-Agent":"epb-export-sync"}),timeout=20)'

for host in HdeMac-mini.local 100.66.101.55; do
  out=$(rsync -a -8 --timeout=120 --itemize-changes -e "$SSH" --exclude='~$*' --exclude='.*' --include='*.xlsx' --exclude='*' \
        "$DIR/" "h@$host:工具中心/匯入/EPB匯出/") || { echo "rsync $host 失敗"; continue; }
  new=$(echo "$out" | awk '/^<f/ {sub(/^[^ ]+ /,""); print}')
  echo "rsync $host OK：${new:-（沒有新檔）}"
  if [ -n "$new" ]; then
    # mini 讀檔後推「涵蓋哪天、能不能用、盲測齊了沒」；檔名走 stdin（有空白、括號）
    printf '%s\n' "$new" | $SSH "h@$host" 'cd ~/工具中心/scripts/核對 && /usr/bin/python3 -W ignore 匯出檔通知.py' && notified=1 || notified=0
    if [ "$notified" = 0 ]; then              # 詳細通知失敗 → 至少推檔名
      echo "詳細通知失敗，改推簡單通知"
      msg="📥 EPB 匯出檔已同步到 mini：$(echo "$new" | awk 'NR>1{printf "、"} {printf "%s", $0}')"   # paste -d 只吃分隔字的第一個位元組，「、」會變亂碼
      $SSH "h@$host" "/usr/bin/python3 -c '$NOTIFY' \"$msg\"" || echo "Discord 通知失敗"
    fi
  fi
  mv "$STAMP.new" "$STAMP"                # 只有 rsync 成功才更新；連不到 mini 時下次觸發會再試
  exit 0
done
echo "兩條路都連不到 mini"
exit 1
