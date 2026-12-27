# PPT Agent

在終端機下指令，直接修改 PowerPoint 裡開著的簡報文字，保留原本的樣式。

需要 Windows、桌面版 PowerPoint、Python 3.12。

## 安裝

在 PowerShell 進入專案資料夾：

```powershell
py -3.12 -m pip install -r requirements.txt
copy .env.example .env        # 已經有 .env 就跳過；填入 OPENROUTER_API_KEY
py -3.12 examples\check_powerpoint.py   # 檢查 PowerPoint 能不能正常修改
```

## 使用

```powershell
py -3.12 -m pptpa                 # 使用 PowerPoint 目前開著的簡報
py -3.12 -m pptpa 報告.pptx        # 或指定檔案
```

- **下指令**：文字直接在 PowerPoint 改變，TUI 以紅色列出原文、綠色列出新內容。
- **微調**：在 TUI 選一格按 Enter 改字，或直接在 PowerPoint 改，TUI 會跟著更新。
- **存檔**：程式不會自動存檔。滿意後自己在 PowerPoint 按 Ctrl+S。

完整操作範例見 [examples/README.md](examples/README.md)。

| 操作 | 作用 |
|---|---|
| Tab | 切換區塊 |
| Ctrl+Z 或 `/undo` | 復原上一次修改（之後又改過的位置不動） |
| F5 | 重新讀取整份簡報 |
| Esc | 停止執行；已經改的部分會保留並列出 |
| `/open 檔名` | 換一份簡報 |
| `/model 名稱` | 暫時換模型 |

`/undo` 是把文字改回去；如果原本被刪掉的段落有特殊格式，在 PowerPoint 按 Ctrl+Z 復原較完整。

## 限制

- 只能改文字框、表格和備忘稿的文字，不能改樣式、圖表、圖片、SmartArt，也不能新增頁面或表格列。
- 文字框若設定了「自動縮小文字」，文字變多時 PowerPoint 可能自己縮小字型，程式會提出警告。
- 簡報文字會送到 `PPTPA_BASE_URL` 設定的模型服務，預設是外網的 OpenRouter。

## 開發

測試使用模擬的 PowerPoint，任何系統都能跑：

```bash
pip install -r requirements-dev.txt && python -m pytest
```
