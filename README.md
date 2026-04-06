# Word Schedule AI Assistant

這是一個以 Colab 為優先、之後可直接放上 GitHub 的行程助理原型。

目標：

- 讀取既有的 Word `.docx` 行程表
- 分析老闆傳來的中文訊息，拆成「新增 / 刪除 / 刪除整天」
- 自動補日期標題列與星期
- 可選擇全自動或逐步人工確認
- 可清除今天以前已過去的行程

## 專案結構

```text
src/schedule_ai/
  config.py            # 執行模式與 API 設定
  models.py            # 行程操作資料模型
  parser.py            # 訊息規則解析 + OpenAI API 補強
  docx_editor.py       # Word 行程表編修
  workflow.py          # 從輸入到輸出的整體流程
colab_runner.py        # Colab / 本機互動入口
requirements.txt
```

## Colab 使用方式

1. 把本專案上傳到 Colab 或直接複製檔案內容。
2. 安裝套件：

```python
!pip install -q -r requirements.txt
```

3. 設定 API Key：

```python
import os
os.environ["OPENAI_API_KEY"] = "你的 API Key"
```

4. 執行：

```python
from colab_runner import run_colab_demo

run_colab_demo()
```

## 執行模式

- `ai_enabled=True`：規則解析後，再交給 OpenAI 做補強
- `manual_parse_review=True`：先看 AI 拆出的操作，再決定是否採用
- `manual_apply_review=True`：每一筆寫入 Word 前都能再確認一次
- `prune_past_days=True`：輸出前刪除今天以前的日期區塊

## 為什麼這版比較穩

- 先用規則處理明確格式，例如 `4/9刪除`、`4/7取消`
- 規則不確定時，再交給模型做結構化輸出
- 所有操作都會保留 `source_text` 與 `confidence`
- 可以整批預覽後再決定是否真正寫入 Word

## OpenAI API 設計

這版使用 Responses API 與結構化輸出。OpenAI 官方文件目前建議新專案優先使用 Responses API，而結構化輸出可讓模型回傳符合 schema 的 JSON，適合把中文訊息拆成固定欄位的行程操作。

參考：

- [Text generation](https://platform.openai.com/docs/guides/chat-completions)
- [Structured model outputs](https://platform.openai.com/docs/guides/structured-outputs?api-mode=responses&lang=python)
- [Models](https://platform.openai.com/docs/models)

## 下一步建議

- 先用你現在的 Word 模板與幾組真實訊息做驗證
- 確認常見語句後，再補更多規則
- 穩定後再接 LINE / Telegram / Email 來源
