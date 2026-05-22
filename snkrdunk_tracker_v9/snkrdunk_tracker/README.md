# SNKRDUNK Daily Price Tracker (v9)

ระบบดึงราคาการ์ดจาก SNKRDUNK วันต่อวัน → 6 sheets

---

## 🆕 v9 = แก้ bug + เพิ่มฟีเจอร์ตามที่ขอ

### 🐛 1. แก้ bug "ราคาใบใหม่ทับใบเก่า"
**ปัญหาเดิม:** จับคู่แถวด้วย `item_id` → ถ้าเปลี่ยน card_code ในแถวเดิม ราคาใบใหม่จะทับใบเก่า

**แก้:** จับคู่ด้วย **`card_code`** แทน → เปลี่ยน code = การ์ดคนละใบ = สร้างแถวใหม่ (ไม่ทับ)

### ⏱ 2. Settings แสดงเวลาประมวลผล
```
| Avg_time_per_card  | 7.8 sec        |  ← เฉลี่ยต่อใบ
| Total_scrape_time  | 12 min 40 sec  |  ← เวลารวมทั้งหมด
```

### 🕐 3. Log เก็บ datetime (มีเวลา)
เปลี่ยน column `run_date` → `run_datetime` = `2026-05-21 09:30:24`

### 💰 4. Analysis sheet ใหม่ — เปรียบเทียบราคาร้าน vs ตลาด
```
| item | card_code   | name_en       | shop_price | avg_PSA10 | avg_A | avg_B | diff_PSA10 | diff_A | diff_B |
|------|-------------|---------------|------------|-----------|-------|-------|------------|--------|--------|
|  1   | SV8 132/106 | Pikachu ex SAR| $820.00    | $968.67   | $575  | $479  | +$148.67   | -$245  | -$341  |
```
- **shop_price** = ราคาขายร้านล่าสุด (user กรอกใน input CSV)
- **avg_X** = เฉลี่ย last sold ≤3 รายการของ condition X
- **diff_X** = avg_X − shop_price (+ = ตลาดแพงกว่าร้าน / − = ถูกกว่า) สีเขียว/แดงอัตโนมัติ

---

## 📥 Input CSV — เพิ่ม column shop_price

```csv
item_id,card_code,shop_price
1,SV8 132/106,820
2,SV-P 098,75
3,SGG 020/019,2500
```

- `shop_price` = ราคาขายร้านล่าสุด (USD) — เว้นว่างได้ถ้ายังไม่มี
- รองรับชื่อ column: `shop_price`, `shop_last_price`, `ราคาขายร้านล่าสุด`, `Shop Price`

---

## 📊 Excel Layout (6 sheets)

| Sheet | เนื้อหา |
|---|---|
| **Settings** | rate (USD→THB, USD→JPY) + เวลาประมวลผล |
| **Master** | Last sold by condition (USD + THB), 3 ตัว/condition รายวัน |
| **MinPrice** | Min ask by condition (USD + THB) รายวัน |
| **JPY_Daily** | Min ask by condition (USD + JPY) รายวัน |
| **Analysis** | shop_price vs avg last sold + diff (snapshot ล่าสุด) |
| **Log** | not_found / error พร้อม datetime |

ทุก price sheet จับคู่แถวด้วย **card_code** → เปลี่ยน code = แถวใหม่

---

## 🚀 ติดตั้ง + รัน

```bash
pip install requests openpyxl beautifulsoup4 lxml
cd snkrdunk_tracker
python run_daily.py
```

## 🧪 ทดสอบ logic

```bash
python scripts/test_with_mock.py
```

---

## 🔧 ปรับแต่ง

- **rate**: Settings sheet B2 (USD→THB), B3 (USD→JPY)
- **condition**: `CONDITION_MAP` + `TARGET_CONDITIONS` ใน scraper, `CONDITIONS` ใน writer
- **rate limit**: `MIN_DELAY` / `MAX_DELAY` ใน scraper
- **reset cache**: `rm data/id_cache.json`

---

## 🛠 Troubleshooting

| อาการ | วิธีแก้ |
|---|---|
| ราคาใบใหม่ทับใบเก่า | แก้แล้วใน v9 (จับคู่ด้วย card_code) |
| diff เป็น "-" | ต้องมีทั้ง shop_price (input) และ avg last sold |
| Analysis ไม่อัปเดต | sheet นี้ rebuild ทุกครั้ง = snapshot ล่าสุดเสมอ |
| ราคา THB/JPY = 0 | กด Ctrl+S ใน Excel เพื่อ recalc |

---

## 📋 Flow (4 requests/card)

```
1. /v1/apparels?productNumber=...  → ถ้าไม่เจอ → /en/v1/search?keyword=...
2. /v1/apparels/{id}                → JPY usedMinPrice
3. /en/v1/trading-cards/{id}/min-prices-by-conditions   → USD min ask
4. /en/v1/products/SW---{id}/used-listings              → USD listings → filter isSold
```
