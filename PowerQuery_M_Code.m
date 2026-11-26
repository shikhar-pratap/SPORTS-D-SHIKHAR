/* ==========================================================================
   POWER QUERY (M CODE) DATA TRANSFORMATION SCRIPTS
   Copy-paste into Power BI Desktop: Home -> Transform Data -> Advanced Editor
   ========================================================================== */

// --------------------------------------------------------------------------
// 1. Dim_Teams
// --------------------------------------------------------------------------
let
    // Update path if needed to your local folder
    Source = Csv.Document(File.Contents("C:\projects\SportsDashboard\data\Dim_Teams.csv"), [Delimiter=",", Columns=8, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"TeamID", type text},
        {"TeamName", type text},
        {"ShortCode", type text},
        {"City", type text},
        {"Stadium", type text},
        {"Capacity", Int64.Type},
        {"Manager", type text},
        {"FoundedYear", Int64.Type}
    })
in
    #"Changed Type"

// --------------------------------------------------------------------------
// 2. Dim_Players
// --------------------------------------------------------------------------
let
    Source = Csv.Document(File.Contents("C:\projects\SportsDashboard\data\Dim_Players.csv"), [Delimiter=",", Columns=8, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"PlayerID", type text},
        {"PlayerName", type text},
        {"TeamID", type text},
        {"Position", type text},
        {"Nationality", type text},
        {"Age", Int64.Type},
        {"JerseyNumber", Int64.Type},
        {"MarketValue_M", type number}
    })
in
    #"Changed Type"

// --------------------------------------------------------------------------
// 3. Fact_Matches
// --------------------------------------------------------------------------
let
    Source = Csv.Document(File.Contents("C:\projects\SportsDashboard\data\Fact_Matches.csv"), [Delimiter=",", Columns=10, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"MatchID", type text},
        {"MatchDate", type date},
        {"Matchweek", Int64.Type},
        {"HomeTeamID", type text},
        {"AwayTeamID", type text},
        {"HomeScore", Int64.Type},
        {"AwayScore", Int64.Type},
        {"Attendance", Int64.Type},
        {"Referee", type text},
        {"Venue", type text}
    }),
    #"Added Scoreline" = Table.AddColumn(#"Changed Type", "Scoreline", each Text.From([HomeScore]) & " - " & Text.From([AwayScore]), type text)
in
    #"Added Scoreline"

// --------------------------------------------------------------------------
// 4. Fact_TeamMatchStats
// --------------------------------------------------------------------------
let
    Source = Csv.Document(File.Contents("C:\projects\SportsDashboard\data\Fact_TeamMatchStats.csv"), [Delimiter=",", Columns=17, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"StatID", type text},
        {"MatchID", type text},
        {"TeamID", type text},
        {"OpponentTeamID", type text},
        {"IsHome", type text},
        {"GoalsFor", Int64.Type},
        {"GoalsAgainst", Int64.Type},
        {"Result", type text},
        {"Points", Int64.Type},
        {"PossessionPct", type number},
        {"Shots", Int64.Type},
        {"ShotsOnTarget", Int64.Type},
        {"ExpectedGoals_xG", type number},
        {"Passes", Int64.Type},
        {"PassAccuracyPct", type number},
        {"Fouls", Int64.Type},
        {"YellowCards", Int64.Type},
        {"Corners", Int64.Type}
    }),
    #"Added Goal Diff" = Table.AddColumn(#"Changed Type", "GoalDifference", each [GoalsFor] - [GoalsAgainst], Int64.Type)
in
    #"Added Goal Diff"

// --------------------------------------------------------------------------
// 5. Fact_PlayerMatchPerformance
// --------------------------------------------------------------------------
let
    Source = Csv.Document(File.Contents("C:\projects\SportsDashboard\data\Fact_PlayerMatchPerformance.csv"), [Delimiter=",", Columns=15, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"PerfID", type text},
        {"MatchID", type text},
        {"PlayerID", type text},
        {"TeamID", type text},
        {"MinutesPlayed", Int64.Type},
        {"Goals", Int64.Type},
        {"Assists", Int64.Type},
        {"Shots", Int64.Type},
        {"ShotsOnTarget", Int64.Type},
        {"PassesAttempted", Int64.Type},
        {"PassCompletionPct", type number},
        {"TacklesWon", Int64.Type},
        {"Interceptions", Int64.Type},
        {"Saves", Int64.Type},
        {"DistanceCovered_km", type number},
        {"MatchRating", type number}
    }),
    #"Added Goal Involvements" = Table.AddColumn(#"Changed Type", "GoalInvolvements", each [Goals] + [Assists], Int64.Type)
in
    #"Added Goal Involvements"

// --------------------------------------------------------------------------
// 6. Dim_Date
// --------------------------------------------------------------------------
let
    Source = Csv.Document(File.Contents("C:\projects\SportsDashboard\data\Dim_Date.csv"), [Delimiter=",", Columns=9, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"Date", type date},
        {"Year", Int64.Type},
        {"Month", Int64.Type},
        {"MonthName", type text},
        {"MonthYear", type text},
        {"Quarter", type text},
        {"DayOfWeek", type text},
        {"DayOfMonth", Int64.Type},
        {"IsWeekend", type text}
    })
in
    #"Changed Type"
