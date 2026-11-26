# Step-by-Step Project Walkthrough Guide
## Sports Team Performance Dashboard (Power BI & Excel)

---

### Step 1: Open the Dataset in Excel
1. Navigate to: `c:\projects\SportsDashboard\data\Sports_Performance_Data.xlsx`.
2. Review the data tabs:
   - **`Dim_Teams`**: Contains 8 premier teams, home stadiums, manager names, capacities.
   - **`Dim_Players`**: 48 star players categorized by role (Forward, Midfielder, Defender, Goalkeeper).
   - **`Fact_Matches`**: 24 competitive fixtures with scores, attendance, venues, and officials.
   - **`Fact_TeamMatchStats`**: Team-level analytics per fixture (Possession %, Shots, xG, Passes, Accuracy).
   - **`Fact_PlayerMatchPerf`**: Player individual performance per fixture (Goals, Assists, Tackles, Distance).
   - **`Dim_Date`**: Calendar dimension for time-series and period analysis.

---

### Step 2: Ingest into Power BI Desktop
1. Open **Power BI Desktop**.
2. Click **Home** -> **Get Data** -> **Excel Workbook**.
3. Select `c:\projects\SportsDashboard\data\Sports_Performance_Data.xlsx`.
4. Select all 6 sheets:
   - `Dim_Teams`
   - `Dim_Players`
   - `Fact_Matches`
   - `Fact_TeamMatchStats`
   - `Fact_PlayerMatchPerf`
   - `Dim_Date`
5. Click **Transform Data** (or directly **Load**).

---

### Step 3: Establish Relationships (Model View)
Navigate to the **Model View** (icon on the left navigation bar). Ensure the following relationships are active (1-to-many, single cross filter):

1. **`Dim_Teams[TeamID]`** $\to$ **`Fact_TeamMatchStats[TeamID]`** (`1:*`)
2. **`Dim_Teams[TeamID]`** $\to$ **`Dim_Players[TeamID]`** (`1:*`)
3. **`Dim_Players[PlayerID]`** $\to$ **`Fact_PlayerMatchPerf[PlayerID]`** (`1:*`)
4. **`Fact_Matches[MatchID]`** $\to$ **`Fact_TeamMatchStats[MatchID]`** (`1:*`)
5. **`Fact_Matches[MatchID]`** $\to$ **`Fact_PlayerMatchPerf[MatchID]`** (`1:*`)
6. **`Dim_Date[Date]`** $\to$ **`Fact_Matches[MatchDate]`** (`1:*`)

---

### Step 4: Add DAX Measures
1. On the **Home** ribbon, click **Enter Data** and name the table `_Measures`.
2. Open `powerbi\DAX_Measures.dax`.
3. Copy and create the measures in Power BI:
   - `Total Matches`
   - `Total Wins`, `Total Draws`, `Total Losses`
   - `Total Points`, `Win Rate %`
   - `Goals Scored`, `Goals Conceded`, `Goal Difference`
   - `Total xG`, `xG Performance Delta`
   - `Player Goals`, `Player Assists`, `Goal Involvements`
   - `Team League Rank`, `Player Goal Rank`

---

### Step 5: Apply Dark Analytics Theme
1. In Power BI Desktop, go to the **View** ribbon.
2. In the **Themes** dropdown, click **Browse for themes...**.
3. Select `c:\projects\SportsDashboard\powerbi\Theme_Sports_Dark.json`.
4. The dashboard will automatically apply the dark theme (Emerald Green, Cyan, Coral Red, and Deep Navy backgrounds).

---

### Step 6: Build the 4 Visual Pages
Refer to `powerbi\Dashboard_Layout_Spec.md` for exact coordinates, visual types, and chart fields.
- **Page 1**: Executive Team Overview (KPI cards, Standings Matrix, Form guide, Goals vs xG).
- **Page 2**: Match Performance (Match slicer, Mirror comparative bar chart, Shot conversion).
- **Page 3**: Player Stats & Scouting (Player slicer, Goals vs Assists bar, Shooting quadrant scatter, Master player grid).
- **Page 4**: Team Comparisons (Side-by-side comparative cards, Tactical quadrant scatter, Possession vs Passing accuracy).
