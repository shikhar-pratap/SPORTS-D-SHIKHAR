# Visual Design & Color Palette Specifications
# Sports Performance Analytics Dashboard

## 1. Palette Themes
- Background Main: `#0B132B` (Deep Navy) or `#0F172A` (Slate Dark)
- Card Containers: `#1C2541` (Navy Slate)
- Accent Primary (Attack / Wins): `#00E676` (Vibrant Emerald Green)
- Accent Secondary (Playmaking / Metrics): `#00B4D8` (Electric Cyan)
- Accent Alert (Losses / Cards / Fouls): `#FF3366` (Neon Coral Red)
- Draws / Neutral: `#FFAA00` (Amber Gold)
- Typography Primary: `#FFFFFF` (High contrast pure white)
- Typography Secondary: `#94A3B8` (Muted cool gray)

---

## 2. Canvas Structure (16:9 - 1920 x 1080)

### Top Navigation Bar (Height: 80px)
- Left: Club / League Logo placeholder + "SPORTS ANALYTICS HUB | PREMIER PERFORMANCE"
- Right: Slicers (Season Dropdown, Matchweek Slider, Team Dropdown, Position Filter)

---

## 3. Page Layout Wireframes

### Page 1: Executive Team Overview
+---------------------------------------------------------------------------------------------------+
| [TOP BAR: Slicers - Team, Date Range, Venue (Home/Away/All)]                                      |
+---------------------------------------------------------------------------------------------------+
| [KPI: Points] | [KPI: Win %] | [KPI: Goals Scored] | [KPI: Goals Conceded] | [KPI: Clean Sheets]  |
| 31 pts        | 71.4%        | 27 Goals            | 11 Conceded           | 6 Sheets             |
+-------------------------------------------------------+-------------------------------------------+
| [Visual 1: League Standing / Points Table]            | [Visual 2: Form Guide (Last 5 Games)]     |
| Rank | Team | P | W | D | L | GF | GA | GD | Pts      | Card with W-W-D-W-L badge indicators      |
| 1    | Liverpool  | 14 | 10 | 2 | 2 | 28 | 12 | +16 | 32| ----------------------------------------- |
| 2    | Man City   | 14 | 9  | 3 | 2 | 29 | 15 | +14 | 30| [Visual 3: Goals vs xG Breakdown]         |
| 3    | Arsenal    | 14 | 8  | 4 | 2 | 24 | 10 | +14 | 28| Clustered column: Actual Goals vs xG      |
+-------------------------------------------------------+-------------------------------------------+
| [Visual 4: Points Progression by Matchweek]           | [Visual 5: Possession vs Shots Matrix]    |
| Line chart: Matchweek (1-14) vs Cumulative Points     | Scatter plot: Avg Possession % vs Shots   |
+-------------------------------------------------------+-------------------------------------------+

### Page 2: Match Performance & Tactical Breakdown
+---------------------------------------------------------------------------------------------------+
| [TOP BAR: Match Selector Dropdown (e.g., "M11: Man City 2 - 2 Arsenal")]                          |
+---------------------------------------------------------------------------------------------------+
| [Team A Logo & Name]              [SCORELINE: 2 - 2]                   [Team B Logo & Name]       |
+---------------------------------------------------------------------------------------------------+
| [Visual 1: Head-to-Head Comparative Bar Chart (Tornado / Mirror Chart)]                           |
| Team A                              Metric                              Team B                    |
| 58%                         <-- Possession % -->                        42%                       |
| 17                          <-- Total Shots -->                         9                         |
| 6                           <-- Shots on Target -->                     4                         |
| 1.84                        <-- Expected Goals (xG) -->                 1.45                      |
| 540                         <-- Total Passes -->                        380                       |
| 88.5%                       <-- Pass Accuracy -->                       82.1%                     |
| 8                           <-- Corners -->                             3                         |
| 11                          <-- Fouls -->                               14                        |
+-------------------------------------------------------+-------------------------------------------+
| [Visual 2: Shot Accuracy vs Conversion]               | [Visual 3: Match Momentum / Timeline]     |
| Donut Chart: On Target vs Off Target                  | Line Chart: Minute-by-minute Shot events  |
+---------------------------------------------------------------------------------------------------+

### Page 3: Player Stats & Scouting Intelligence
+---------------------------------------------------------------------------------------------------+
| [TOP BAR: Team Filter | Position Filter | Player Multi-Select Slicer]                             |
+---------------------------------------------------------------------------------------------------+
| [Visual 1: Player Profile Card]                       | [Visual 2: Top Goal Contributors]         |
| Photo / Silhouette, Age, Nationality, Position, Rating| Horizontal Bar: Goals + Assists           |
+-------------------------------------------------------+-------------------------------------------+
| [Visual 3: Radar / Spider Chart (or Multi-Metric Bar)]| [Visual 4: Shooting Efficiency Quadrant]  |
| - Shooting (xG, Shots/90)                             | Scatter Plot:                             |
| - Passing (Pass Acc %, Key Passes)                    | X-axis: Shots on Target                   |
| - Work Rate (Distance km)                             | Y-axis: Goals Scored                      |
| - Defensive (Tackles, Interceptions)                  | Bubble size: Minutes Played               |
+-------------------------------------------------------+-------------------------------------------+
| [Visual 5: Comprehensive Player Master Table]                                                     |
| Player Name | Pos | Matches | Mins | Goals | Assists | Shot Acc % | Pass % | Tackles | Rating   |
+---------------------------------------------------------------------------------------------------+

### Page 4: Team Comparisons & Radar Benchmarking
+---------------------------------------------------------------------------------------------------+
| [Slicer: Team 1 (e.g. Arsenal)]            VS            [Slicer: Team 2 (e.g. Liverpool)]        |
+---------------------------------------------------------------------------------------------------+
| [Visual 1: Side-by-Side KPI Cards Comparison]                                                     |
| Team 1: 28 pts | 1.71 GF/M | 0.71 GA/M       vs       Team 2: 32 pts | 2.00 GF/M | 0.85 GA/M      |
+---------------------------------------------------------------------------------------------------+
| [Visual 2: Tactical Profile Comparison]               | [Visual 3: Attacking vs Defensive Balance]|
| Clustered Bar:                                        | 4-Quadrant Bubble Chart:                  |
| - Avg Possession %                                    | X-axis: Goals Scored                      |
| - Shot Conversion %                                   | Y-axis: Goals Conceded (Inverted)         |
| - Clean Sheet %                                       | Top-Right Quadrant = Title Contenders     |
| - Defensive Pressures & Tackles                       | Bottom-Left Quadrant = Underperforming    |
+---------------------------------------------------------------------------------------------------+
