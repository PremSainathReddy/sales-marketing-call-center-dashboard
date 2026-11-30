# 📞 Sales & Marketing Call Center Dashboard

> Turn 200,000 raw call records into clear answers: who performs, why calls fail, what customers talk about and where they call from.

An interactive **Microsoft Excel dashboard** for a Sales & Marketing call center. Managers get a one-screen summary of overall call performance and can **select any agent** to instantly see their success rate, abandoned-call reasons, products discussed, monthly trend, ratings and customer locations.

![Dashboard Preview](screenshots/dashboard_full.png)

## 🎥 Demo Video

<video src="https://github.com/user-attachments/assets/b398b16e-cf1e-48ce-97a8-e36bc3d482e1" controls width="100%"></video>
---

## 📌 The Problem

A call center handles thousands of calls every month, but the raw data is just a long table of records. A manager who wants simple answers, like *Which agent handles the most calls? Why are calls being abandoned? Which products convert poorly? Which states do customers call from?*, has to filter, count and chart the data by hand every time.

It is slow and inconsistent, and there is no single view to compare agents or spot problems early.

## 💡 The Solution

This dashboard answers those questions in a few clicks:

> Pick an agent → every KPI, chart and title updates → spot weak areas → decide on coaching or process fixes.

What used to be manual filtering and counting becomes one interactive screen that is easy to read, present and share.

---

## 🎯 Project Summary

This is a complete analytics workflow built in Excel, not just a set of charts:

1. **Prepare:** clean and structure 200,000 call records (agent, outcome, product, reason, state, time of day, rating, duration, month).
2. **Model:** build summary tables and calculations that feed every KPI and chart.
3. **Analyse:** success, failure and abandonment rates, agent ranking, product conversion, abandonment reasons and monthly trends.
4. **Communicate:** a clean dashboard with interactive controls so a manager can explore without touching formulas.

### Why it matters
- Shows **which agents need coaching** and which perform well
- Reveals **why calls are abandoned**, so operations can fix the biggest causes first
- Shows **which products convert poorly**, to guide scripts and training
- Reveals **when and where customers call from**, to plan staffing
- Turns raw data into **decisions**, the core of data analytics

### Technical highlights
- Data loaded and refreshed through **Power Query** (200,000 rows, 18 columns)
- Agent drill-down using a **dropdown linked to lookup formulas** (`INDEX`, `VLOOKUP`, `XLOOKUP`), with **named ranges** (`Filter`, `Selected_Agent`)
- **Dynamic titles** built with `TEXTJOIN` and text concatenation, so every heading changes with the selected agent
- **11 PivotTables** connected to **Month and Time-of-Day slicers**
- **3 VBA macros** for the Unfilter button, the Open/Close Filter panel and the Map/Chart toggle
- Max and min month markers on the trend chart, plus Top-5 vs Others splits
- Conditional formatting and a consistent visual theme
- Macro-enabled workbook (`.xlsm`) with a separate Analysis sheet that feeds the dashboard

---

## ✨ Features

| Module | What it does |
|---|---|
| 📊 **KPI Cards** | Total, successful, failed and abandoned calls at a glance |
| 🎛️ **Agent Selector** | Choose any agent from a dropdown (13 agents); lookup formulas pull that agent's numbers into every chart, KPI and title |
| 👥 **Total Calls by Agent** | Ranked bar chart with the top 5 agents highlighted and their share of all calls |
| 🍩 **Call Outcome** | Success rate of the selected agent as a donut chart |
| ⭐ **Rating & Duration** | Average customer rating and average call duration (minutes) per agent |
| 🛍️ **Products Discussed** | Success vs failure for Travel Package, Loans, Internet Package, Insurance and Electronics |
| 🚫 **Abandoned-Call Reasons** | Technical issues, long wait time, customer hung up, agent not available |
| 📈 **Monthly Call Trend** | Line chart across the year with Max and Min months marked |
| 🕒 **Month & Time Slicers** | Filter by month and by Morning / Afternoon / Evening, with an Open/Close Filter panel and an **Unfilter** button (macro) |
| 🚻 **Caller Gender Split** | Male vs female call volume and share |
| 🗺️ **Customer Locations** | Calls by state with a Top-5 vs Others split, plus a **Show Map / Show Chart** toggle (macro) |

---

## 📸 Results

### Overview: KPIs and agent ranking
Across **200,000 calls**, **41.8%** were successful, **35.9%** failed and **22.3%** were abandoned. The **top 5 agents handle 69%** of all calls.

| Metric | Value | Share |
|---|---|---|
| Total Calls | 200,000 | 100% |
| Successful Calls | 83,519 | 41.8% |
| Failed Calls | 71,837 | 35.9% |
| Abandoned Calls | 44,644 | 22.3% |
| Calls from Male customers | 139,556 | 70% |
| Calls from Female customers | 60,444 | 30% |

![Overview](screenshots/overview.png)

### Agent drill-down (example: Ava Sandoval)
Select an agent to see their outcome, rating, duration, products, abandon reasons and monthly trend.

![Agent View](screenshots/agent_view.png)

### Customer locations and time filter
See which states customers call from, switch between Morning, Afternoon and Evening, and open the map view.

![Locations](screenshots/locations.png)

---

## 🔍 Sample Insights (Agent: Ava Sandoval)

- Handles the **highest call volume (40,000 calls)**, but only **20% were successful**, compared with about **42% across the center**. This is a clear coaching opportunity.
- Average customer rating is **4.3** and average call duration is **18.6 minutes**.
- Call volume **peaked in March (3,466)** and **dipped in February (3,136)**.
- **New York (6,472), California (4,847) and North Carolina (4,662)** are the top calling states, and the **top 5 states make up 58%** of her calls.
- Conversion is about **28–29% for every product**, which points to how calls are handled rather than to any one product.

---

## 🛠️ Tech Stack

- **Tool:** Microsoft Excel (`.xlsm`)
- **Data loading:** Power Query (connection to the `Dataset` query)
- **Lookups and formulas:** `INDEX`, `VLOOKUP`, `XLOOKUP`, `TEXTJOIN`, text concatenation, named ranges
- **Analysis:** 11 PivotTables and a dedicated `Analysis` sheet of helper tables
- **Interactivity:** Form Control dropdown, 2 slicers (Months, Time of Day), buttons
- **Automation:** VBA macros
- **Visualisation:** Bar, donut, stacked bar and line charts, map chart, conditional formatting
- **Concepts:** Data cleaning, KPI tracking, dynamic titles, dashboard design, business storytelling

---

## 🧱 Project Structure

```
├── Sales_Marketing_Dashboard.xlsm   # Interactive Excel dashboard
├── Sales_Marketing_Dashboard.pdf    # Static PDF preview
├── Dashboard_Request.pdf            # Business requirement
├── screenshots/                     # Images used in this README
└── README.md
```

---

## ⚙️ How It Works

1. **Load:** Power Query loads the call records into the `Dataset` sheet. A calculated column joins first and last name into one **Agent** name.
2. **Summarise:** PivotTables and formulas on the `Analysis` sheet calculate totals and rates by agent, product, reason, month, state and time of day.
3. **Select:** The agent dropdown stores the chosen position in a cell named `Filter`. `INDEX` turns it into the agent name (`Selected_Agent`) and `VLOOKUP` finds that agent's matching value.
4. **Look up:** `XLOOKUP` formulas fetch the selected agent's rows from the helper tables and feed the donut, product, abandon-reason, trend and state charts.
5. **Refresh titles:** Title cells join text with the agent name, so headings like *"Ava Sandoval Call Outcome"* update automatically.
6. **Filter and navigate:** Slicers filter the pivots by month and time of day, and macros handle the Unfilter, Open/Close Filter and Map/Chart buttons.
7. **Decide:** Managers compare agents, find weak spots and plan coaching and process fixes.

---

## 🚀 Getting Started

### 1. Download the repository
```bash
git clone https://github.com/PremSainathReddy/sales-marketing-call-center-dashboard.git.
cd sales-marketing-call-center-dashboard
```
Or click **Code → Download ZIP** on GitHub.

### 2. Open the workbook
Open `Sales_Marketing_Dashboard.xlsm` in **Microsoft Excel (desktop)**.

### 3. Enable content
Click **Enable Content** when prompted so the buttons and macros work.

> Excel Online does not run macros. Use the PDF export for a quick preview.

---

## 📖 Usage

1. Open the dashboard sheet (`DashBoard` or `DashBoard_Customized`).
2. Use **Choose Call Agent** to select an agent and watch the charts, cards and titles update.
3. Click **Open Filter** to show the Months slicer, and use the **Morning / Afternoon / Evening** buttons to filter by time of day.
4. Click **Unfilter** to clear the month and time filters.
5. Click **Show Map** to see where customers call from, and **Show Chart** to switch back.
6. Read the *Products Discussed* and *Abandoned Calls* charts to see where calls are being lost.

---

## 🔒 Data Note

This project uses a **sample call-center dataset** for learning and portfolio purposes. It contains no real customer contact details. If you adapt the dashboard to real data, keep customer information private and do not commit it to a public repository.

---

## 🔮 Future Improvements

- Add a "All agents" option to the dropdown
- Add a date-range slicer and week-by-week trends
- Add target vs actual success rate for each agent
- Refresh data automatically with Power Query
- Rebuild the dashboard in Power BI for sharing online
- Add agent-vs-agent comparison and a leaderboard

---

## ⚠️ Disclaimer

This project is for educational and portfolio purposes. All figures come from a sample dataset and should not be treated as real business results.

---

## 👤 Author

**Mallavalla Prem Sainath Reddy**
B.Tech CSE, G. Pullaiah College of Engineering and Technology

- GitHub: [@PremSainathReddy](https://github.com/PremSainathReddy)
- LinkedIn: [thisdataguy](https://linkedin.com/in/thisdataguy)

⭐ If you found this project useful, consider giving it a star!