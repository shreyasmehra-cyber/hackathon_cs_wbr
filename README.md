# CS WBR Automation — Lenskart Customer Service

> **One-prompt weekly update** for the CS WBR Sheet and WBR Deck, powered by live Power BI semantic models via Claude + MCP.

---

## What This Does

Each week, this workflow automatically:

1. **Pulls actuals** from three live Power BI semantic models via XMLA
2. **Fills the India Review tab** in `CS_WBR_Sheet.xlsx` — correct row, correct column, with all formulas and formatting copied from the prior week
3. **Updates Executive Summary\_India** — VLOOKUP array formula bumped to the new week column
4. **Rebuilds 2 pre-read slides** in `CS_WBR_Deck.pptx` — Top 3 / Bottom 3 metrics, initiatives mapping, re-prioritisation table, and new strategic recommendations
5. **Applies Lenskart brand formatting** throughout — navy/teal palette, alternating rows, frozen panes, verified zero-overflow slide layout

---

## Semantic Models

| Model | Workspace | Key Measures |
|---|---|---|
| Post Order Tickets Analysis | Customer Service | `Total Contacts`, `chatbot_contacts`, `ivr_contacts`, `FCR %`, `CSAT %`, `Avg Resolution TAT`, `Chat IRT/FRT`, `Inbound call KPIs`, `Agent Contacts` |
| AI PFU Bot Accuracy | Customer Service | `Accuracy_Per`, `Total_item`, `Bot Direct %` |
| Return Approval Report | Warehouse Operations | `Approval Requests`, `Requests Accepted/Rejected`, `Warranty Approval Rate`, `Bot Decision %` |

**DAX date filter pattern:**
```dax
-- Post Order Tickets Analysis & Return Approval
CALCULATETABLE(ROW(...),
    Dim_Date_TimeLine[Date] >= DATE(yyyy,mm,dd),
    Dim_Date_TimeLine[Date] <= DATE(yyyy,mm,dd))

-- AI PFU Bot Accuracy (note underscore)
... Dim_Date_Time_Line[Date] >= DATE(yyyy,mm,dd) ...
```

---

## India Review — Row → Measure Mapping

| Row | Metric | Source | Model |
|---|---|---|---|
| 2 | Overall Contacts | `Total Contacts` | Post Order |
| 6 | Chat | `chatbot_contacts` | Post Order |
| 9 | Chat Agent Connect | `Chat Combined` | Post Order |
| 11 | Inbound (IVR) | `ivr_contacts` | Post Order |
| 14 | IB Agent Connect | `Inbound Calls (Inbound)` | Post Order |
| 17 | PRG Inbound | `PRG Inbound Calls (Inbound)` | Post Order |
| 22 | Social | `Social` | Post Order |
| 27 | Email | `Email` | Post Order |
| 30 | PFU Overall | `Total_item` | AI PFU Bot |
| 46 | Total Live Chats | `chatbot_contacts_livechat` | Post Order |
| 49 | Total WhatsApp | `chatbot_contacts_whatsapp` | Post Order |
| 93 | Total Tickets | `Tickets` | Post Order |
| 94 | CSAT % | `CSAT (%)` | Post Order |
| 95 | FCR % | `FCR (%)` | Post Order |
| 99 | Avg Resolution TAT | `Avg Ticket Creation-Resolution Time (hrs) ÷ 24` | Post Order |
| 139 | Avg Wait Time IB | `Avg Wait Time (in min) (Inbound)` → `time()` | Post Order |
| 144 | Avg AHT IB | `Avg Handling Time (in min) (Inbound)` → `time()` | Post Order |
| 168 | Avg FRT Chat | `Avg First Response Time (in min) (Chat)` → `time()` | Post Order |
| 173 | Avg IRT Chat | `Avg Intermediate Response Time (in min) (Chat)` → `time()` | Post Order |
| 332–337 | Return Approval metrics | `Approval Requests`, `Accepted`, `Rejected`, `Warranty Approval Rate` | Return Approval |
| 350 | AHT Agent (mins) | `Avg Handling Time (in min) (Inbound)` | Post Order |

**Rows carried forward from prior week** (no live model): repeat % (68–89), quality (207–231), CSAT by channel (218–228), refund TAT (234–235), pending tickets (194–204), Social Spam (24), CEO escalations (306–309).

---

## Excel Update Logic

```
New column = prior_col + 1   (e.g. CK→CL each week)

India Review:
  - Copy all formatting + formulas from CK → CL, bumping CK→CL in formula strings
  - Write actuals to hardcoded rows (see mapping above)
  - Time values stored as datetime.time; convert float minutes:
      total_sec = round(mins * 60); time(h, m, s)

Executive Summary_India:
  - Copy CI (col 87) → CJ (col 88), formatting + formulas
  - Array formula: bump CI$2 → CJ$2
  - Date header: =CI2+7
  - All data rows auto-pull via VLOOKUP from India Review — no manual fill needed
```

---

## Lenskart Brand Palette

| Token | Hex | Usage |
|---|---|---|
| Navy | `#1B3A6B` | Headers, section bars, table headers |
| Teal | `#44B3E1` | Accent line, current-week column header |
| Steel | `#DAE9F8` | Current-week data cell background |
| Ice | `#C0E6F5` | Secondary highlights |
| Off-White | `#F7F9FC` | Alternating row fill |
| Mid-Grey | `#64748B` | Secondary / caption text |
| Green | `#226B3A` | Positive signal |
| Red | `#C62828` | Negative signal / critical |
| Amber | `#ED8936` | Watch-out / re-prioritise |

Font: **Calibri** throughout. Excel col A width = 40, weekly cols = 10.

---

## Deck Specs

- **Dimensions:** 9,144,000 × 5,143,500 EMU (10" × 5.625", 16:9 widescreen)
- **Pre-read slides:** positions 2–3 (slide76.xml, slide77.xml in unpacked XML)
- **Layout ref:** `slideLayout11.xml` (blank)
- **Overflow check** before packing:
  ```python
  for shape in slide.shapes:
      assert (shape.left or 0) + (shape.width or 0) <= 9144000
      assert (shape.top  or 0) + (shape.height or 0) <= 5143500
  ```

---

## Pre-Read Structure

**Slide 1 — Performance Pulse** (3-column layout)
- Left: Top 3 WoW improvements with metric cards
- Centre: Bottom 3 underperformers with signal colour
- Right: Initiatives map — each metric linked to live/planned initiatives from the *Initiative Timelines* tab, with re-prioritisation flags

**Slide 2 — Strategic Initiatives**
- Section A: Re-prioritisation table (6 existing initiatives) pulled from *Initiative Timelines* tab
- Section B: New initiative proposals generated from performance signals

---

## Files

| File | Description |
|---|---|
| `CS_WBR_Sheet.xlsx` | Running WBR data sheet — India Review + Executive Summary |
| `CS_WBR_Deck.pptx` | 77-slide WBR deck — pre-read at slides 2–3 |

---

*Maintained by Claude (Anthropic) via Power BI MCP integration. Brand: Lenskart Customer Service.*
