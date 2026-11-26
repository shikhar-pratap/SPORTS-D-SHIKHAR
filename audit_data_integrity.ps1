$teams = Import-Csv .\data\Dim_Teams.csv
$players = Import-Csv .\data\Dim_Players.csv
$matches = Import-Csv .\data\Fact_Matches.csv
$teamStats = Import-Csv .\data\Fact_TeamMatchStats.csv
$playerStats = Import-Csv .\data\Fact_PlayerMatchPerformance.csv
$dates = Import-Csv .\data\Dim_Date.csv

Write-Host "--- DATA AUDIT CHECKLIST ---"
Write-Host "Teams count: $($teams.Count) (Expected: 8)"
Write-Host "Players count: $($players.Count) (Expected: 48, 6 per team)"
Write-Host "Matches count: $($matches.Count) (Expected: 24)"
Write-Host "Team match stats count: $($teamStats.Count) (Expected: 48, 2 per match)"
Write-Host "Player match performance count: $($playerStats.Count)"
Write-Host "Date dimension rows: $($dates.Count)"

# Check 1: Teams in Players exist in Dim_Teams
$teamIDs = $teams.TeamID
$invalidPlayerTeams = $players | Where-Object { $_.TeamID -notin $teamIDs }
Write-Host "Invalid TeamIDs in Dim_Players: $($invalidPlayerTeams.Count)"

# Check 2: Teams in Matches exist in Dim_Teams
$invalidHomeTeams = $matches | Where-Object { $_.HomeTeamID -notin $teamIDs }
$invalidAwayTeams = $matches | Where-Object { $_.AwayTeamID -notin $teamIDs }
Write-Host "Invalid HomeTeamIDs in Fact_Matches: $($invalidHomeTeams.Count)"
Write-Host "Invalid AwayTeamIDs in Fact_Matches: $($invalidAwayTeams.Count)"

# Check 3: Matches in Fact_TeamMatchStats match Fact_Matches
$matchIDs = $matches.MatchID
$invalidTeamStatMatches = $teamStats | Where-Object { $_.MatchID -notin $matchIDs }
Write-Host "Invalid MatchIDs in Fact_TeamMatchStats: $($invalidTeamStatMatches.Count)"

# Check 4: Match Scores consistency between Fact_Matches and Fact_TeamMatchStats
$scoreMismatches = 0
foreach ($m in $matches) {
    $hStat = $teamStats | Where-Object { $_.MatchID -eq $m.MatchID -and $_.IsHome -eq "Home" }
    $aStat = $teamStats | Where-Object { $_.MatchID -eq $m.MatchID -and $_.IsHome -eq "Away" }
    
    if ([int]$hStat.GoalsFor -ne [int]$m.HomeScore -or [int]$hStat.GoalsAgainst -ne [int]$m.AwayScore) {
        $scoreMismatches++
    }
    if ([int]$aStat.GoalsFor -ne [int]$m.AwayScore -or [int]$aStat.GoalsAgainst -ne [int]$m.HomeScore) {
        $scoreMismatches++
    }
}
Write-Host "Score mismatches between Fact_Matches and Fact_TeamMatchStats: $scoreMismatches"

# Check 5: Player IDs in Fact_PlayerMatchPerformance exist in Dim_Players
$playerIDs = $players.PlayerID
$invalidPerfPlayers = $playerStats | Where-Object { $_.PlayerID -notin $playerIDs }
Write-Host "Invalid PlayerIDs in Fact_PlayerMatchPerformance: $($invalidPerfPlayers.Count)"

# Check 6: Goal totals comparison (Sum of team goals vs sum of player goals)
$totalTeamGoals = ($teamStats | Measure-Object -Property GoalsFor -Sum).Sum
$totalPlayerGoals = ($playerStats | Measure-Object -Property Goals -Sum).Sum
Write-Host "Total Team Goals For: $totalTeamGoals"
Write-Host "Total Player Goals Recorded: $totalPlayerGoals"

# Check 7: Date format in Fact_Matches vs Dim_Date
$dateKeys = $dates.Date
$invalidMatchDates = $matches | Where-Object { $_.MatchDate -notin $dateKeys }
Write-Host "Matches with dates not in Dim_Date: $($invalidMatchDates.Count)"

Write-Host "--- DATA AUDIT COMPLETE ---"
