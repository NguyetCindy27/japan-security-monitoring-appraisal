# Cybersecurity Monitoring Expansion to Japan: Investment Appraisal

**Question.** Should a Vietnamese technology group that already runs a 24/7 security monitoring service invest a capped amount (up to 15 bn VND over 3 years, with a first tranche of at most 5 bn VND for a 12-month pilot with one Japanese partner) to serve Japan as a subcontractor for Japanese security providers that sell to small and medium-sized enterprises (SMEs)? If it goes ahead, what subcontract price and how many customers would it need to pay back?

**Answer in one line.** Not on the base case. With one partner paying 10,000 yen per customer unit per month, the project needs up to **9.6 bn VND**, cumulative cash flow is still **−9.6 bn VND** after 36 months and NPV is **−8.6 bn VND** at a 10% discount rate. Monitoring breaks even month by month at about **420 customer units**, but one partner brings about **260**. The subcontract price and the number of customers one 24/7 position can serve decide the result: at 12,000 yen and 200 customer units per position, break-even falls to about **200**.

Deliverables (Vietnamese): [investment report (PDF)](report/B%C3%A1o%20c%C3%A1o%20%C4%91%E1%BA%A7u%20t%C6%B0%20m%E1%BB%9F%20r%E1%BB%99ng%20gi%C3%A1m%20s%C3%A1t%20an%20ninh%20m%E1%BA%A1ng%20sang%20Nh%E1%BA%ADt%20B%E1%BA%A3n.pdf) · [slides, 12 pages (PDF)](deck/Slide%20m%E1%BB%9F%20r%E1%BB%99ng%20gi%C3%A1m%20s%C3%A1t%20an%20ninh%20m%E1%BA%A1ng%20sang%20Nh%E1%BA%ADt%20B%E1%BA%A3n.pdf) · [Excel model with live formulas](model/M%C3%B4%20h%C3%ACnh%20t%C3%A0i%20ch%C3%ADnh%20m%E1%BB%9F%20r%E1%BB%99ng%20gi%C3%A1m%20s%C3%A1t%20an%20ninh%20m%E1%BA%A1ng%20sang%20Nh%E1%BA%ADt%20B%E1%BA%A3n.xlsx) · [price data of 96 registered Otasuketai services (CSV)](data/B%E1%BA%A3ng%20gi%C3%A1%20Otasuketai%202026.csv).

**How the service works.** Japanese SMEs buy a security package from a Japanese provider (the partner), which sells, signs and supports the customer. The devices and agents sit at the customer's site; alerts go to the monitoring centre in Vietnam, where the group, as subcontractor, triages, analyses and gives first response. The whole operations team is in Vietnam: in the base case each 24/7 position needs 5 first-level analysts, plus a second-level analyst, a Vietnamese–Japanese bilingual coordinator working Japanese office hours and half a manager, so 7.5 people from month 1 and 12.5 from month 20.

> Market figures are sourced; company parameters without a public source are assumptions, marked in the workbook so they can be replaced with internal data. The appraisal is at pre-feasibility level and is not legal or financial advice.

---

## Key terms

- **Customer unit**: one end customer of about 50 users (one device each), matching the 50-device price tier of SOC99, the only registered service that publishes its monitoring fee separately. All customer counts use this unit.
- **24/7 position**: one seat kept staffed for 8,760 hours a year. By working hours it needs about 4.87 people; the model uses 5 (three shifts, four crews).
- **Otasuketai**: a programme run by Japan's Information-technology Promotion Agency (IPA) that registers all-in-one security services for SMEs (monitoring, a help desk, on-site incident response and basic cyber insurance). The name means "support team" and is kept in Japanese.
- **SCS**: Japan's voluntary supply-chain security evaluation system (levels ★3 and ★4). The Vietnamese team would only help prepare documents and evidence; it does not grant or confirm a level.

## Key findings

| Scenario | Peak funding, first 12 months | Peak funding, 36 months | First month with positive net cash flow | Customer units at month 36 | NPV, 36 months (10%) | IRR | Discounted payback |
|---|---|---|---|---|---|---|---|
| Downside | 6.4 bn VND | 17.5 bn VND | none | 131 | −15.3 bn VND | none | not within 36 months |
| **Base** | **4.6 bn VND** | **9.6 bn VND** | **none** | **262** | **−8.6 bn VND** | **none** | **not within 36 months** |
| Upside | 1.9 bn VND | 1.9 bn VND | month 9 | 434 | 4.0 bn VND | 98% a year | month 23 |

IRR does not exist in the downside and base cases because net cash flow is negative every month. NPV covers the 36 months only, with no value after that; the 10% discount rate is an assumption to be replaced by the group's cost of capital.

Customer units needed to break even each month (monitoring only, year-1 pay, 158 VND/yen):

| Subcontract price (yen per customer unit per month) | 100 per position | 150 per position | 200 per position |
|---|---|---|---|
| 8,000 | over 1,000 | over 1,000 | 520 |
| 10,000 | over 1,000 | **420** | 330 |
| 12,000 | over 1,000 | 270 | 200 |
| 14,000 | 300 | 230 | 170 |

1. **Demand exists, but SMEs rarely pay on their own.** In 2025, 143 of the 226 ransomware cases reported to Japan's National Police Agency hit SMEs, yet only about 2% of SMEs in IPA's 2024 survey used an Otasuketai service. Buying is driven by large customers' requirements, subsidies (up to two thirds of fees for up to two years) and the SCS evaluation system (applications expected from March 2027). The best target is medium-sized SMEs, not micro firms.
2. **Prices are capped, so the monitoring share is thin.** 17 of the 33 network-monitoring services sit exactly at the 10,000-yen monthly cap. SOC99 lists 20,000 yen per month for monitoring at its 50-device tier; assuming the Japanese partner keeps 40–60% for sales and customer care gives a subcontract price of 8,000–12,000 yen per customer unit.
3. **Cheap labour is not enough.** A tier-1 analyst in Vietnam costs about 27% of the reference cost of an IT operations employee in Japan (the two are not the same job title). The problem is the fixed cost of the team (tier-2 analysts, bilingual coordinators, a manager, tools): at base-case capacity one position earns 237 M VND a month against 180 M VND of variable cost, leaving 57 M VND to cover about 216 M VND of fixed cost each month.
4. **Exchange rate risk is large.** Revenue is in yen and costs are in dong; if the rate falls from 158 to 145 VND per yen, the break-even point at 10,000 yen rises from 420 to 600 customer units.
5. **Recommendation.** Pilot only if, before signing, the partner accepts at least 12,000 yen per customer unit and a one-month trial on real alert volumes shows one 24/7 position can serve at least 200 customer units. Then stop or continue at fixed milestones: at least 30 customer units by month 6; funding of no more than 5 bn VND, at least 80 customer units and at least one SCS document-support job a month by month 12; a positive contribution margin per position and a second partner in year 2; a hard cap of 15 bn VND.

## Method

1. **Demand**: IPA's 2024 SME survey (4,191 firms), National Police Agency figures and SME counts by segment from Japan's SME Agency.
2. **Prices**: the price lists of all 96 registered Otasuketai services, collected from IPA's comparison page and PDF lists into a CSV, with the subcontract price derived from SOC99's monitoring fee.
3. **Staffing cost**: Vietnamese pay from job postings and salary reports, plus Japan's occupational pay data for IT operations; employer costs include 14 months' pay, 21.5% compulsory insurance, 2% union fee and a night-shift allowance.
4. **Capacity per 24/7 position**: inferred from Japanese prices (a Japanese provider staffing in Japan needs about 147 customer units per position just to cover pay), tested at 100, 150 and 200.
5. **Cash flow**: 36 months, monthly, in dong, before corporate income tax; revenue in yen converted at the scenario exchange rate; discounted at 10% a year for NPV, IRR and discounted payback.
6. **Scenarios and sensitivity**: downside, base and upside cases change price, exchange rate, customer growth, capacity, pay and costs together; break-even grids by price, capacity and exchange rate.

## Limits

- Capacity per position, the revenue split with the partner, setup cost, tool cost and bilingual coordinator pay have no direct public source; they are marked in the workbook and tested by sensitivity.
- Japanese withholding tax and the cost of hedging the exchange rate are not modelled. Vietnam's 0% VAT on exported services is assumed to apply.
- Customer retention after the two-year subsidy ends has no data.
- If personal data is processed in Vietnam, the transfer must meet Japan's Act on the Protection of Personal Information (consent, or an equivalent protection system with ongoing supervision); technical logs and alerts are not automatically personal data, so data should be classified before signing.

## Repository layout

```
report/   Word report and PDF; build_report.js (docx)
deck/     PowerPoint deck and PDF; build_deck.js (pptxgenjs), cf_series.json (cash-flow series from the model)
model/    Excel model; build_model.py (openpyxl), xl_layout.py (column widths, wrapping, print setup)
data/     Bảng giá Otasuketai 2026.csv (96 services), otasuketai_raw.py, analyze.py (price statistics)
charts/   cumulative cash-flow chart (PNG) in Vietnamese and English, used in the report
```

## Rebuild

The Excel model, report and deck are already in the repository; this is only needed to regenerate them. Requirements: Python 3.10 or newer and Node.js 18 or newer.

### 0. Install the tools if they are missing

Check first: `py --version` and `node --version` on Windows, `python3 --version` and `node --version` on macOS.

**Windows (PowerShell):**

```powershell
winget install --id Python.Python.3.12 -e
winget install --id OpenJS.NodeJS.LTS -e
# Reopen PowerShell afterwards. Allow the venv activation script and npm to run (once per user):
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

If `winget` is not recognised, use the installers from [python.org](https://www.python.org/downloads/) (tick "Add python.exe to PATH") and [nodejs.org](https://nodejs.org/).

**macOS (Terminal):**

```bash
# Homebrew, if it is not installed yet (see brew.sh)
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
brew install python@3.12 node
```

### 1. Set up

**Windows (PowerShell), from the repository folder:**

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1          # CMD: .venv\Scripts\activate.bat
py -m pip install -r requirements.txt
npm install docx pptxgenjs
```

**macOS (Terminal), from the repository folder:**

```bash
python3.12 -m venv .venv              # or python3 if it is 3.10 or newer
source .venv/bin/activate
python -m pip install -r requirements.txt
npm install docx pptxgenjs
```

### 2. Build

With the virtual environment active, the commands are the same on both systems (on Windows you can type `py` instead of `python`):

```bash
python model/build_model.py     # formulas only; open in Excel (or recalculate in LibreOffice) to see values
node report/build_report.js "report/Báo cáo đầu tư mở rộng giám sát an ninh mạng sang Nhật Bản.docx"
node deck/build_deck.js "deck/Slide mở rộng giám sát an ninh mạng sang Nhật Bản.pptx"
python data/analyze.py          # price statistics for the 96 services
```

---

## Tóm tắt tiếng Việt

Bài thẩm định đầu tư ở mức tiền khả thi: một tập đoàn công nghệ Việt Nam đã có dịch vụ giám sát an ninh mạng 24/7 cân nhắc mở rộng sang thị trường Nhật Bản với vai trò nhà thầu phụ cho các nhà cung cấp dịch vụ an ninh mạng Nhật phục vụ doanh nghiệp vừa và nhỏ. Kết luận: chưa nên đầu tư theo phương án 1 đối tác, giá thầu phụ 10.000 yên/khách hàng quy đổi. Ở kịch bản cơ sở, dự án cần tối đa 9,6 tỷ đồng, dòng tiền lũy kế vẫn âm 9,6 tỷ đồng sau 36 tháng và NPV âm 8,6 tỷ đồng (lãi suất chiết khấu 10%/năm). Báo cáo, bộ slide và mô hình Excel đều bằng tiếng Việt.
