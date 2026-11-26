# Sports Team Performance Dashboard
> **End-to-End Analytics Project using Microsoft Power BI and Excel**  
> *Track Player Statistics, Match Performance, Tactical Efficiency, and Team Comparisons*

---

## 📌 Project Overview
This project delivers a comprehensive, production-grade **Sports Analytics & Team Performance Dashboard** built on modern data modeling principles (Star Schema) and designed for elite football (soccer) clubs, coaches, analysts, and scouts.

The solution bridges **Microsoft Excel** (for tabular data entry, operational tracking, and ad-hoc analysis) and **Power BI** (for interactive data models, advanced DAX KPIs, and dynamic visual storytelling).

---

## 🗂️ Project Directory Structure

```text
SportsDashboard/
├── data/
│   ├── Sports_Performance_Data.xlsx          # Multi-sheet Excel master database
│   ├── Dim_Teams.csv                         # Dimension: Teams, stadiums, managers
│   ├── Dim_Players.csv                       # Dimension: Player profiles, positions, market values
│   ├── Dim_Date.csv                          # Dimension: Calendar & time intelligence
│   ├── Fact_Matches.csv                      # Fact: Match fixtures, venues, scores, attendance
│   ├── Fact_TeamMatchStats.csv               # Fact: Granular team-level match metrics & xG
│   └── Fact_PlayerMatchPerformance.csv       # Fact: Individual player match performance (90 min)
├── powerbi/
│   ├── DAX_Measures.dax                      # Complete DAX formula library (30+ measures)
│   ├── PowerQuery_M_Code.m                   # Power Query M transformation scripts
│   ├── Dashboard_Layout_Spec.md              # Visual wireframes, theme colors, and layout specs
│   └── Theme_Sports_Dark.json                # Custom Power BI dark theme configuration
├── scripts/
│   ├── generate_datasets.ps1                 # Dataset generation script
│   ├── convert_to_excel.ps1                  # COM automation script
│   └── build_openxml_xlsx.ps1               # OpenXML Excel generator
└── documentation/
    └── Project_Walkthrough_Guide.md          # Comprehensive step-by-step setup guide
```

---

## 📊 1. Data Architecture & Data Model (Star Schema)

The dashboard utilizes a relational **Star Schema** to ensure high-performance querying and accurate filter propagation in Power BI:

```mermaid
erDiagram
    Dim_Teams ||--o{ Fact_Matches : "HomeTeamID / AwayTeamID"
    Dim_Teams ||--o{ Fact_TeamMatchStats : "TeamID"
    Dim_Teams ||--o{ Dim_Players : "TeamID"
    Dim_Players ||--o{ Fact_PlayerMatchPerformance : "PlayerID"
    Fact_Matches ||--o{ Fact_TeamMatchStats : "MatchID"
    Fact_Matches ||--o{ Fact_PlayerMatchPerformance : "MatchID"
    Dim_Date ||--o{ Fact_Matches : "Date = MatchDate"
```

### Table Dictionary:
1. **`Dim_Teams`**: `TeamID` (PK), `TeamName`, `ShortCode`, `City`, `Stadium`, `Capacity`, `Manager`, `FoundedYear`
2. **`Dim_Players`**: `PlayerID` (PK), `PlayerName`, `TeamID` (FK), `Position`, `Nationality`, `Age`, `JerseyNumber`, `MarketValue_M`
3. **`Dim_Date`**: `Date` (PK), `Year`, `Month`, `MonthName`, `Quarter`, `DayOfWeek`, `IsWeekend`
4. **`Fact_Matches`**: `MatchID` (PK), `MatchDate` (FK), `Matchweek`, `HomeTeamID` (FK), `AwayTeamID` (FK), `HomeScore`, `AwayScore`, `Attendance`, `Referee`, `Venue`
5. **`Fact_TeamMatchStats`**: `StatID` (PK), `MatchID` (FK), `TeamID` (FK), `OpponentTeamID` (FK), `IsHome`, `GoalsFor`, `GoalsAgainst`, `Result`, `Points`, `PossessionPct`, `Shots`, `ShotsOnTarget`, `ExpectedGoals_xG`, `Passes`, `PassAccuracyPct`, `Fouls`, `YellowCards`, `Corners`
6. **`Fact_PlayerMatchPerformance`**: `PerfID` (PK), `MatchID` (FK), `PlayerID` (FK), `TeamID` (FK), `MinutesPlayed`, `Goals`, `Assists`, `Shots`, `ShotsOnTarget`, `PassesAttempted`, `PassCompletionPct`, `TacklesWon`, `Interceptions`, `Saves`, `DistanceCovered_km`, `MatchRating`

---

## 📈 2. Core Dashboard Pages & Features

### **Page 1: Executive Team Overview**
- **Headline KPIs**: Total Points, Win Rate %, Goals Scored, Goals Conceded, Goal Difference, Clean Sheets.
- **League Standing Table**: Interactive table displaying Matches Played, W, D, L, GF, GA, GD, and Points.
- **Form Guide**: Last 5 matches momentum tracker (`W-W-D-L-W`).
- **Goals vs Expected Goals (xG)**: Over/under-performance analysis evaluating clinical execution.
- **Cumulative Points Progression**: Time-series chart tracking points velocity over the season.

### **Page 2: Match Performance & Tactical Breakdown**
- **Match Selector Filter**: Filter by any individual fixture (e.g., *Manchester City 2 - 2 Arsenal*).
- **Head-to-Head Comparative Mirror Chart**:
  - Possession %
  - Shots & Shots on Target
  - Expected Goals (xG)
  - Passing Accuracy %
  - Corners, Fouls & Disciplinary metrics
- **Shot Conversion Funnel**: Shots $\to$ Shots on Target $\to$ Goals.

### **Page 3: Player Stats & Scouting Intelligence**
- **Player Profiler**: Deep dive into individual player metrics (Goals, Assists, Minutes, Market Value).
- **Shooting Efficiency Scatter Plot**:
  - **X-axis**: Shots on Target
  - **Y-axis**: Goals Scored
  - **Bubble Size**: Total Minutes Played
- **Pass Completion vs Defensive Actions**: Identify high-workrate midfielders and defenders.
- **Master Player Roster**: Searchable grid ranked by Player Rating and Goal Involvements.

### **Page 4: Team Comparisons & Benchmarking**
- **Dual Slicers**: Select **Team A** vs **Team B** dynamically.
- **Tactical Balance Quadrant**:
  - **X-axis**: Attacking Power (Goals / xG per Match)
  - **Y-axis**: Defensive Solidity (Goals Conceded per Match)
- **Home vs Away Disparity**: Compare how teams perform at home versus on the road.

---

## ⚡ 3. DAX Formulas Highlight (Sample)

| Metric | DAX Implementation | Description |
| :--- | :--- | :--- |
| **Win Rate %** | `DIVIDE(CALCULATE(COUNTROWS(Fact_TeamMatchStats), Fact_TeamMatchStats[Result] = "Win"), DISTINCTCOUNT(Fact_TeamMatchStats[MatchID]), 0)` | Computes winning percentage |
| **Goal Difference** | `SUM(Fact_TeamMatchStats[GoalsFor]) - SUM(Fact_TeamMatchStats[GoalsAgainst])` | Net goal differential |
| **xG Performance** | `SUM(Fact_TeamMatchStats[GoalsFor]) - SUM(Fact_TeamMatchStats[ExpectedGoals_xG])` | Positive = overperforming xG |
| **Goal Involvements** | `SUM(Fact_PlayerMatchPerformance[Goals]) + SUM(Fact_PlayerMatchPerformance[Assists])` | Combined goals & assists |
| **Team Rank** | `RANKX(ALL(Dim_Teams[TeamName]), [Total Points] * 1000 + [Goal Difference], , DESC, Dense)` | Dynamic league standing rank |

*(Full library with 30+ formulas is available in [powerbi/DAX_Measures.dax](file:///c:/projects/SportsDashboard/powerbi/DAX_Measures.dax))*

---

## 🚀 4. How to Open and Use the Project

### Option A: Using Microsoft Excel
1. Open [data/Sports_Performance_Data.xlsx](file:///c:/projects/SportsDashboard/data/Sports_Performance_Data.xlsx).
2. The workbook includes dedicated sheets for `Dim_Teams`, `Dim_Players`, `Fact_Matches`, `Fact_TeamMatchStats`, `Fact_PlayerMatchPerf`, and `Dim_Date`.
3. Use Excel Pivot Tables (`Insert -> PivotTable`) to run ad-hoc pivot summaries.

### Option B: Building in Power BI Desktop
1. Launch **Power BI Desktop**.
2. Click **Get Data** $\to$ **Excel Workbook** (select `data/Sports_Performance_Data.xlsx`) OR **Folder / CSV** (point to `data/`).
3. Select all 6 tables and click **Load**.
4. Open the **Model View** and verify the Star Schema relationships.
5. Create a new table named `_Measures` and paste the formulas from [powerbi/DAX_Measures.dax](file:///c:/projects/SportsDashboard/powerbi/DAX_Measures.dax).
6. Import the custom theme file [powerbi/Theme_Sports_Dark.json](file:///c:/projects/SportsDashboard/powerbi/Theme_Sports_Dark.json) under `View -> Themes -> Browse for themes`.
7. Follow the visual layout blueprints in [powerbi/Dashboard_Layout_Spec.md](file:///c:/projects/SportsDashboard/powerbi/Dashboard_Layout_Spec.md) to assemble the visuals.
