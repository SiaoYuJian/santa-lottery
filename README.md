# 🎅 Santa 小遊戲統計與公平抽獎系統

本專案用於整理六項聖誕小遊戲的完成名單，並以**公開透明、可重現驗證**的方式進行加權隨機抽獎。

> **隱私保護說明**：為保護參與者個資，真實員工名單與中獎檔案皆列於 `.gitignore` 不上傳至 GitHub；本 Repo 附上虛擬範例檔案 `sample_participants.xlsx` 供任何人直接測試與驗證演算法。

---

## 抽獎公平性規則

1. **加權機率**：每完成 1 個小遊戲計為 `0.1` 權重，完成 6 個小遊戲計為 `0.6`（在加權抽樣中，權重 `0.1 ~ 0.6` 與 `1 ~ 6` 張抽獎券的數學機率完全相同）。
2. **不放回抽樣**：每抽出 1 位中獎者即從獎池中移除，確保不會重複中獎，抽滿 **30 名**即停止。
3. **時間亂數種子（Random Seed）**：每次抽獎使用當下系統時間 `time.time_ns()` 作為 Python `random.Random(seed)` 的亂數種子，並直接顯示於前端介面與匯出的 Excel 檔案中。
4. **核心演算法**（見 [`lottery_core.py`](lottery_core.py)）：
   ```python
   def draw_winners(participants, count=30, seed=None):
       if seed is None:
           seed = time.time_ns()
       rng = random.Random(seed)
       pool = [p for p in participants if p["weight"] > 0]
       winners = []
       for rank in range(1, min(count, len(pool)) + 1):
           weights = [p["weight"] for p in pool]
           winner = rng.choices(pool, weights=weights, k=1)[0]
           pool.remove(winner)
           winners.append({"rank": rank, **winner})
       return seed, winners
   ```

---

## 快速開始

### 1. 安裝相依套件
```bash
pip install -r requirements.txt
```

### 2. 整合六份小遊戲表格（若有 `table/*.xlsx`）
```bash
python3 merge_tables.py
```
此指令會讀取 `table/` 內所有 `.xlsx`，輸出整合表格 `merged_participants.xlsx`。

### 3. 啟動前端抽獎介面（適合錄影）
```bash
python3 app.py
```
開啟瀏覽器前往 `http://127.0.0.1:5000`：
- 畫面將顯示**總參加人數**、**中獎名額（30 人）**與**總抽獎權重**。
- 點擊 **「開始抽獎（一次抽出 30 名）」** 即以當下時間產生 Seed 並一次抽出 30 位得主。
- 點擊 **「匯出中獎名單 (.xlsx)」** 下載含名次、名單、Random Seed 與開獎時間的 Excel 檔。

### 4. 命令列重現驗證
輸入錄影畫面或中獎表格中紀錄的 `Random Seed`，即可 100% 重現相同中獎順序：
```bash
python3 lottery_core.py --input merged_participants.xlsx --seed <YOUR_SEED>
```
若使用公開範例檔測試：
```bash
python3 lottery_core.py --input sample_participants.xlsx --seed 123456789
```
