#!/bin/bash
# 尚美線上排班：雙擊後把 public 資料夾上架到 Firebase
cd "$(dirname "$0")" || exit 1
PROJECT="shangmei-inventory"; SITE="shangmei-schedule"; URL="https://$SITE.web.app"
export PATH="/opt/homebrew/bin:/usr/local/bin:$PATH" LANG="zh_TW.UTF-8"
done_() { echo; read -r -p "按 Enter 關閉視窗" _; exit "${1:-0}"; }
fail() { echo; echo "❌ $1"; done_ 1; }

echo "=============================="
echo "  尚美線上排班　上架到 Firebase"
echo "=============================="

# 1. 後端網址
API=$(sed -n "s/^window\.SM_API='\(.*\)';.*/\1/p" public/config.js)
RE='^https://script\.google\.com/macros/s/[A-Za-z0-9_-]+/exec$'
if ! [[ "$API" =~ $RE ]]; then
  echo; echo "還差一個「後端網址」，要先在 Google 的程式編輯頁按「部署」才會有。"
  echo "它的開頭是 https://script.google.com/macros/s/，結尾是 /exec"
  echo "（不是 shangmei-schedule.web.app，那是上架完成後給大家用的網址）"
  for n in 1 2 3 4 5; do
    echo; read -r -p "請貼上後端網址，再按 Enter：" API; API="$(printf '%s' "$API" | tr -d '[:space:]')"
    [[ "$API" =~ $RE ]] && break
    case "$API" in
      *web.app*) echo "這是上架後的網址，不是後端網址，請再貼一次。";;
      *script.google.com/home*|*/edit*) echo "這是程式編輯頁的網址。請在那一頁按「部署」，複製「網頁應用程式」下面的網址。";;
      *docs.google.com*) echo "這是試算表的網址，不是後端網址，請再貼一次。";;
      */dev) echo "這是測試用的網址，請複製 /exec 結尾的那一個。";;
      *) echo "網址格式不對，請再貼一次。";;
    esac
  done
  [[ "$API" =~ $RE ]] || fail "還沒有正確的後端網址，這次先不上架。"
  printf "// 後端網址（Apps Script 部署後的 /exec 網址）。由「上架到Firebase.command」填入。\nwindow.SM_API='%s';\n" "$API" > public/config.js
fi
echo; echo "① 檢查後端…"
curl -sSL -m 60 "$API" | grep -q '"ok":true' || fail "後端沒有回應。請確認 Apps Script 已部署成「網頁應用程式」，存取權是「所有人」。"
echo "   正常"

# 2. Firebase 工具
echo; echo "② 準備 Firebase 工具（第一次要等 1 到 3 分鐘）…"
if command -v firebase >/dev/null 2>&1; then FB=(firebase)
elif command -v npx >/dev/null 2>&1 && [ "$(node -p 'parseInt(process.versions.node)' 2>/dev/null || echo 0)" -ge 20 ]; then FB=(npx -y firebase-tools@latest)
else
  BIN="$HOME/.cache/firebase-cli/firebase"; mkdir -p "$(dirname "$BIN")"
  [ -x "$BIN" ] || { curl -fL --progress-bar -o "$BIN.part" https://firebase.tools/bin/macos/latest && chmod +x "$BIN.part" && mv "$BIN.part" "$BIN"; } || fail "下載 Firebase 工具失敗，請確認網路後再試。"
  FB=("$BIN")
fi
"${FB[@]}" --version || fail "Firebase 工具無法執行。請把這個畫面截圖給 Claude。"

# 3. 登入（已登入會直接略過）
echo; echo "③ 確認登入（需要時會開瀏覽器，請選 rickchen816@gmail.com）…"
"${FB[@]}" login || fail "沒有登入成功。"
OUT=$("${FB[@]}" hosting:sites:list --project "$PROJECT" 2>&1) || { echo "$OUT"; fail "這個帳號讀不到專案 ${PROJECT}，請確認登入的是 rickchen816@gmail.com。"; }

# 4. 網站（第一次自動建立，不會動到耗材盤點）
if ! echo "$OUT" | grep -qE "(^|[^A-Za-z0-9-])$SITE([^A-Za-z0-9-]|$)"; then
  echo; echo "④ 第一次上架，建立網站 ${SITE}…"
  "${FB[@]}" hosting:sites:create "$SITE" --project "$PROJECT" --non-interactive || fail "網站沒有建立成功。如果訊息說名稱已被使用，請截圖給 Claude 換一個名稱。"
fi

echo; echo "⑤ 上架中…"
"${FB[@]}" deploy --only "hosting:$SITE" --project "$PROJECT" --non-interactive || fail "上架失敗，請把這個畫面截圖給 Claude。"
echo; echo "✅ 上架完成：${URL}"
command -v open >/dev/null 2>&1 && open "$URL"
done_ 0
