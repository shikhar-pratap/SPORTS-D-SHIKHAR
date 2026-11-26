# generate_datasets.ps1
# Script to create relational sports dashboard data (CSV and Excel formats)

$ErrorActionPreference = "Stop"

# 1. Teams
$teams = @(
    [PSCustomObject]@{ TeamID = "T01"; TeamName = "Manchester City"; ShortCode = "MCI"; City = "Manchester"; Stadium = "Etihad Stadium"; Capacity = 53400; Manager = "Pep Guardiola"; FoundedYear = 1894 }
    [PSCustomObject]@{ TeamID = "T02"; TeamName = "Liverpool FC"; ShortCode = "LIV"; City = "Liverpool"; Stadium = "Anfield"; Capacity = 61276; Manager = "Arne Slot"; FoundedYear = 1892 }
    [PSCustomObject]@{ TeamID = "T03"; TeamName = "Arsenal FC"; ShortCode = "ARS"; City = "London"; Stadium = "Emirates Stadium"; Capacity = 60704; Manager = "Mikel Arteta"; FoundedYear = 1886 }
    [PSCustomObject]@{ TeamID = "T04"; TeamName = "Aston Villa"; ShortCode = "AVL"; City = "Birmingham"; Stadium = "Villa Park"; Capacity = 42640; Manager = "Unai Emery"; FoundedYear = 1874 }
    [PSCustomObject]@{ TeamID = "T05"; TeamName = "Tottenham Hotspur"; ShortCode = "TOT"; City = "London"; Stadium = "Tottenham Hotspur Stadium"; Capacity = 62850; Manager = "Ange Postecoglou"; FoundedYear = 1882 }
    [PSCustomObject]@{ TeamID = "T06"; TeamName = "Chelsea FC"; ShortCode = "CHE"; City = "London"; Stadium = "Stamford Bridge"; Capacity = 40343; Manager = "Enzo Maresca"; FoundedYear = 1905 }
    [PSCustomObject]@{ TeamID = "T07"; TeamName = "Newcastle United"; ShortCode = "NEW"; City = "Newcastle"; Stadium = "St James' Park"; Capacity = 52305; Manager = "Eddie Howe"; FoundedYear = 1892 }
    [PSCustomObject]@{ TeamID = "T08"; TeamName = "Manchester United"; ShortCode = "MUN"; City = "Manchester"; Stadium = "Old Trafford"; Capacity = 74310; Manager = "Ruben Amorim"; FoundedYear = 1878 }
)
$teams | Export-Csv -Path ".\data\Dim_Teams.csv" -NoTypeInformation -Encoding UTF8

# 2. Players
$players = @(
    # Manchester City
    [PSCustomObject]@{ PlayerID = "P001"; PlayerName = "Erling Haaland"; TeamID = "T01"; Position = "Forward"; Nationality = "Norway"; Age = 24; JerseyNumber = 9; MarketValue_M = 180.0 }
    [PSCustomObject]@{ PlayerID = "P002"; PlayerName = "Kevin De Bruyne"; TeamID = "T01"; Position = "Midfielder"; Nationality = "Belgium"; Age = 33; JerseyNumber = 17; MarketValue_M = 50.0 }
    [PSCustomObject]@{ PlayerID = "P003"; PlayerName = "Phil Foden"; TeamID = "T01"; Position = "Midfielder"; Nationality = "England"; Age = 24; JerseyNumber = 47; MarketValue_M = 150.0 }
    [PSCustomObject]@{ PlayerID = "P004"; PlayerName = "Rodri Hernandez"; TeamID = "T01"; Position = "Midfielder"; Nationality = "Spain"; Age = 28; JerseyNumber = 16; MarketValue_M = 130.0 }
    [PSCustomObject]@{ PlayerID = "P005"; PlayerName = "Ruben Dias"; TeamID = "T01"; Position = "Defender"; Nationality = "Portugal"; Age = 27; JerseyNumber = 3; MarketValue_M = 80.0 }
    [PSCustomObject]@{ PlayerID = "P006"; PlayerName = "Ederson Moraes"; TeamID = "T01"; Position = "Goalkeeper"; Nationality = "Brazil"; Age = 31; JerseyNumber = 31; MarketValue_M = 35.0 }

    # Liverpool
    [PSCustomObject]@{ PlayerID = "P007"; PlayerName = "Mohamed Salah"; TeamID = "T02"; Position = "Forward"; Nationality = "Egypt"; Age = 32; JerseyNumber = 11; MarketValue_M = 55.0 }
    [PSCustomObject]@{ PlayerID = "P008"; PlayerName = "Luis Diaz"; TeamID = "T02"; Position = "Forward"; Nationality = "Colombia"; Age = 27; JerseyNumber = 7; MarketValue_M = 80.0 }
    [PSCustomObject]@{ PlayerID = "P009"; PlayerName = "Alexis Mac Allister"; TeamID = "T02"; Position = "Midfielder"; Nationality = "Argentina"; Age = 25; JerseyNumber = 10; MarketValue_M = 75.0 }
    [PSCustomObject]@{ PlayerID = "P010"; PlayerName = "Dominik Szoboszlai"; TeamID = "T02"; Position = "Midfielder"; Nationality = "Hungary"; Age = 24; JerseyNumber = 8; MarketValue_M = 75.0 }
    [PSCustomObject]@{ PlayerID = "P011"; PlayerName = "Virgil van Dijk"; TeamID = "T02"; Position = "Defender"; Nationality = "Netherlands"; Age = 33; JerseyNumber = 4; MarketValue_M = 30.0 }
    [PSCustomObject]@{ PlayerID = "P012"; PlayerName = "Alisson Becker"; TeamID = "T02"; Position = "Goalkeeper"; Nationality = "Brazil"; Age = 32; JerseyNumber = 1; MarketValue_M = 28.0 }

    # Arsenal
    [PSCustomObject]@{ PlayerID = "P013"; PlayerName = "Bukayo Saka"; TeamID = "T03"; Position = "Forward"; Nationality = "England"; Age = 23; JerseyNumber = 7; MarketValue_M = 140.0 }
    [PSCustomObject]@{ PlayerID = "P014"; PlayerName = "Kai Havertz"; TeamID = "T03"; Position = "Forward"; Nationality = "Germany"; Age = 25; JerseyNumber = 29; MarketValue_M = 75.0 }
    [PSCustomObject]@{ PlayerID = "P015"; PlayerName = "Martin Odegaard"; TeamID = "T03"; Position = "Midfielder"; Nationality = "Norway"; Age = 25; JerseyNumber = 8; MarketValue_M = 110.0 }
    [PSCustomObject]@{ PlayerID = "P016"; PlayerName = "Declan Rice"; TeamID = "T03"; Position = "Midfielder"; Nationality = "England"; Age = 25; JerseyNumber = 41; MarketValue_M = 120.0 }
    [PSCustomObject]@{ PlayerID = "P017"; PlayerName = "William Saliba"; TeamID = "T03"; Position = "Defender"; Nationality = "France"; Age = 23; JerseyNumber = 2; MarketValue_M = 80.0 }
    [PSCustomObject]@{ PlayerID = "P018"; PlayerName = "David Raya"; TeamID = "T03"; Position = "Goalkeeper"; Nationality = "Spain"; Age = 29; JerseyNumber = 22; MarketValue_M = 35.0 }

    # Aston Villa
    [PSCustomObject]@{ PlayerID = "P019"; PlayerName = "Ollie Watkins"; TeamID = "T04"; Position = "Forward"; Nationality = "England"; Age = 28; JerseyNumber = 11; MarketValue_M = 65.0 }
    [PSCustomObject]@{ PlayerID = "P020"; PlayerName = "Leon Bailey"; TeamID = "T04"; Position = "Forward"; Nationality = "Jamaica"; Age = 27; JerseyNumber = 31; MarketValue_M = 42.0 }
    [PSCustomObject]@{ PlayerID = "P021"; PlayerName = "John McGinn"; TeamID = "T04"; Position = "Midfielder"; Nationality = "Scotland"; Age = 30; JerseyNumber = 7; MarketValue_M = 30.0 }
    [PSCustomObject]@{ PlayerID = "P022"; PlayerName = "Youri Tielemans"; TeamID = "T04"; Position = "Midfielder"; Nationality = "Belgium"; Age = 27; JerseyNumber = 8; MarketValue_M = 30.0 }
    [PSCustomObject]@{ PlayerID = "P023"; PlayerName = "Ezri Konsa"; TeamID = "T04"; Position = "Defender"; Nationality = "England"; Age = 27; JerseyNumber = 4; MarketValue_M = 35.0 }
    [PSCustomObject]@{ PlayerID = "P024"; PlayerName = "Emiliano Martinez"; TeamID = "T04"; Position = "Goalkeeper"; Nationality = "Argentina"; Age = 32; JerseyNumber = 23; MarketValue_M = 28.0 }

    # Tottenham
    [PSCustomObject]@{ PlayerID = "P025"; PlayerName = "Son Heung-min"; TeamID = "T05"; Position = "Forward"; Nationality = "South Korea"; Age = 32; JerseyNumber = 7; MarketValue_M = 45.0 }
    [PSCustomObject]@{ PlayerID = "P026"; PlayerName = "Dominic Solanke"; TeamID = "T05"; Position = "Forward"; Nationality = "England"; Age = 27; JerseyNumber = 19; MarketValue_M = 45.0 }
    [PSCustomObject]@{ PlayerID = "P027"; PlayerName = "James Maddison"; TeamID = "T05"; Position = "Midfielder"; Nationality = "England"; Age = 27; JerseyNumber = 10; MarketValue_M = 70.0 }
    [PSCustomObject]@{ PlayerID = "P028"; PlayerName = "Dejan Kulusevski"; TeamID = "T05"; Position = "Midfielder"; Nationality = "Sweden"; Age = 24; JerseyNumber = 21; MarketValue_M = 55.0 }
    [PSCustomObject]@{ PlayerID = "P029"; PlayerName = "Cristian Romero"; TeamID = "T05"; Position = "Defender"; Nationality = "Argentina"; Age = 26; JerseyNumber = 17; MarketValue_M = 65.0 }
    [PSCustomObject]@{ PlayerID = "P030"; PlayerName = "Guglielmo Vicario"; TeamID = "T05"; Position = "Goalkeeper"; Nationality = "Italy"; Age = 28; JerseyNumber = 1; MarketValue_M = 35.0 }

    # Chelsea
    [PSCustomObject]@{ PlayerID = "P031"; PlayerName = "Cole Palmer"; TeamID = "T06"; Position = "Midfielder"; Nationality = "England"; Age = 22; JerseyNumber = 20; MarketValue_M = 90.0 }
    [PSCustomObject]@{ PlayerID = "P032"; PlayerName = "Nicolas Jackson"; TeamID = "T06"; Position = "Forward"; Nationality = "Senegal"; Age = 23; JerseyNumber = 15; MarketValue_M = 40.0 }
    [PSCustomObject]@{ PlayerID = "P033"; PlayerName = "Moises Caicedo"; TeamID = "T06"; Position = "Midfielder"; Nationality = "Ecuador"; Age = 23; JerseyNumber = 25; MarketValue_M = 75.0 }
    [PSCustomObject]@{ PlayerID = "P034"; PlayerName = "Enzo Fernandez"; TeamID = "T06"; Position = "Midfielder"; Nationality = "Argentina"; Age = 23; JerseyNumber = 8; MarketValue_M = 75.0 }
    [PSCustomObject]@{ PlayerID = "P035"; PlayerName = "Levi Colwill"; TeamID = "T06"; Position = "Defender"; Nationality = "England"; Age = 21; JerseyNumber = 6; MarketValue_M = 50.0 }
    [PSCustomObject]@{ PlayerID = "P036"; PlayerName = "Robert Sanchez"; TeamID = "T06"; Position = "Goalkeeper"; Nationality = "Spain"; Age = 27; JerseyNumber = 1; MarketValue_M = 20.0 }

    # Newcastle
    [PSCustomObject]@{ PlayerID = "P037"; PlayerName = "Alexander Isak"; TeamID = "T07"; Position = "Forward"; Nationality = "Sweden"; Age = 25; JerseyNumber = 14; MarketValue_M = 75.0 }
    [PSCustomObject]@{ PlayerID = "P038"; PlayerName = "Anthony Gordon"; TeamID = "T07"; Position = "Forward"; Nationality = "England"; Age = 23; JerseyNumber = 10; MarketValue_M = 60.0 }
    [PSCustomObject]@{ PlayerID = "P039"; PlayerName = "Bruno Guimaraes"; TeamID = "T07"; Position = "Midfielder"; Nationality = "Brazil"; Age = 27; JerseyNumber = 39; MarketValue_M = 85.0 }
    [PSCustomObject]@{ PlayerID = "P040"; PlayerName = "Joelinton"; TeamID = "T07"; Position = "Midfielder"; Nationality = "Brazil"; Age = 28; JerseyNumber = 7; MarketValue_M = 40.0 }
    [PSCustomObject]@{ PlayerID = "P041"; PlayerName = "Fabian Schar"; TeamID = "T07"; Position = "Defender"; Nationality = "Switzerland"; Age = 32; JerseyNumber = 5; MarketValue_M = 10.0 }
    [PSCustomObject]@{ PlayerID = "P042"; PlayerName = "Nick Pope"; TeamID = "T07"; Position = "Goalkeeper"; Nationality = "England"; Age = 32; JerseyNumber = 22; MarketValue_M = 15.0 }

    # Manchester United
    [PSCustomObject]@{ PlayerID = "P043"; PlayerName = "Bruno Fernandes"; TeamID = "T08"; Position = "Midfielder"; Nationality = "Portugal"; Age = 30; JerseyNumber = 8; MarketValue_M = 65.0 }
    [PSCustomObject]@{ PlayerID = "P044"; PlayerName = "Rasmus Hojlund"; TeamID = "T08"; Position = "Forward"; Nationality = "Denmark"; Age = 21; JerseyNumber = 9; MarketValue_M = 65.0 }
    [PSCustomObject]@{ PlayerID = "P045"; PlayerName = "Alejandro Garnacho"; TeamID = "T08"; Position = "Forward"; Nationality = "Argentina"; Age = 20; JerseyNumber = 17; MarketValue_M = 50.0 }
    [PSCustomObject]@{ PlayerID = "P046"; PlayerName = "Kobbie Mainoo"; TeamID = "T08"; Position = "Midfielder"; Nationality = "England"; Age = 19; JerseyNumber = 37; MarketValue_M = 55.0 }
    [PSCustomObject]@{ PlayerID = "P047"; PlayerName = "Lisandro Martinez"; TeamID = "T08"; Position = "Defender"; Nationality = "Argentina"; Age = 26; JerseyNumber = 6; MarketValue_M = 50.0 }
    [PSCustomObject]@{ PlayerID = "P048"; PlayerName = "Andre Onana"; TeamID = "T08"; Position = "Goalkeeper"; Nationality = "Cameroon"; Age = 28; JerseyNumber = 24; MarketValue_M = 35.0 }
)
$players | Export-Csv -Path ".\data\Dim_Players.csv" -NoTypeInformation -Encoding UTF8

# 3. Matches
$matches = @(
    [PSCustomObject]@{ MatchID = "M01"; MatchDate = "2024-08-18"; Matchweek = 1; HomeTeamID = "T06"; AwayTeamID = "T01"; HomeScore = 0; AwayScore = 2; Attendance = 39818; Referee = "Anthony Taylor"; Venue = "Stamford Bridge" }
    [PSCustomObject]@{ MatchID = "M02"; MatchDate = "2024-08-17"; Matchweek = 1; HomeTeamID = "T03"; AwayTeamID = "T07"; HomeScore = 2; AwayScore = 0; Attendance = 60261; Referee = "Michael Oliver"; Venue = "Emirates Stadium" }
    [PSCustomObject]@{ MatchID = "M03"; MatchDate = "2024-08-17"; Matchweek = 1; HomeTeamID = "T02"; AwayTeamID = "T04"; HomeScore = 2; AwayScore = 0; Attendance = 60190; Referee = "Simon Hooper"; Venue = "Anfield" }
    [PSCustomObject]@{ MatchID = "M04"; MatchDate = "2024-08-16"; Matchweek = 1; HomeTeamID = "T08"; AwayTeamID = "T05"; HomeScore = 1; AwayScore = 0; Attendance = 73297; Referee = "Robert Jones"; Venue = "Old Trafford" }
    [PSCustomObject]@{ MatchID = "M05"; MatchDate = "2024-08-24"; Matchweek = 2; HomeTeamID = "T01"; AwayTeamID = "T04"; HomeScore = 4; AwayScore = 1; Attendance = 52317; Referee = "Paul Tierney"; Venue = "Etihad Stadium" }
    [PSCustomObject]@{ MatchID = "M06"; MatchDate = "2024-08-25"; Matchweek = 2; HomeTeamID = "T04"; AwayTeamID = "T03"; HomeScore = 0; AwayScore = 2; Attendance = 41589; Referee = "Michael Oliver"; Venue = "Villa Park" }
    [PSCustomObject]@{ MatchID = "M07"; MatchDate = "2024-08-25"; Matchweek = 2; HomeTeamID = "T02"; AwayTeamID = "T06"; HomeScore = 2; AwayScore = 1; Attendance = 60284; Referee = "John Brooks"; Venue = "Anfield" }
    [PSCustomObject]@{ MatchID = "M08"; MatchDate = "2024-09-01"; Matchweek = 3; HomeTeamID = "T08"; AwayTeamID = "T02"; HomeScore = 0; AwayScore = 3; Attendance = 73738; Referee = "Anthony Taylor"; Venue = "Old Trafford" }
    [PSCustomObject]@{ MatchID = "M09"; MatchDate = "2024-09-01"; Matchweek = 3; HomeTeamID = "T07"; AwayTeamID = "T05"; HomeScore = 2; AwayScore = 1; Attendance = 52211; Referee = "Robert Jones"; Venue = "St James' Park" }
    [PSCustomObject]@{ MatchID = "M10"; MatchDate = "2024-09-15"; Matchweek = 4; HomeTeamID = "T05"; AwayTeamID = "T03"; HomeScore = 0; AwayScore = 1; Attendance = 61645; Referee = "Jarred Gillett"; Venue = "Tottenham Hotspur Stadium" }
    [PSCustomObject]@{ MatchID = "M11"; MatchDate = "2024-09-22"; Matchweek = 5; HomeTeamID = "T01"; AwayTeamID = "T03"; HomeScore = 2; AwayScore = 2; Attendance = 53046; Referee = "Michael Oliver"; Venue = "Etihad Stadium" }
    [PSCustomObject]@{ MatchID = "M12"; MatchDate = "2024-09-28"; Matchweek = 6; HomeTeamID = "T07"; AwayTeamID = "T01"; HomeScore = 1; AwayScore = 1; Attendance = 52248; Referee = "Jarred Gillett"; Venue = "St James' Park" }
    [PSCustomObject]@{ MatchID = "M13"; MatchDate = "2024-09-28"; Matchweek = 6; HomeTeamID = "T06"; AwayTeamID = "T04"; HomeScore = 4; AwayScore = 2; Attendance = 39723; Referee = "Paul Tierney"; Venue = "Stamford Bridge" }
    [PSCustomObject]@{ MatchID = "M14"; MatchDate = "2024-09-29"; Matchweek = 6; HomeTeamID = "T08"; AwayTeamID = "T05"; HomeScore = 0; AwayScore = 3; Attendance = 73587; Referee = "Chris Kavanagh"; Venue = "Old Trafford" }
    [PSCustomObject]@{ MatchID = "M15"; MatchDate = "2024-10-05"; Matchweek = 7; HomeTeamID = "T01"; AwayTeamID = "T08"; HomeScore = 3; AwayScore = 1; Attendance = 53120; Referee = "Anthony Taylor"; Venue = "Etihad Stadium" }
    [PSCustomObject]@{ MatchID = "M16"; MatchDate = "2024-10-19"; Matchweek = 8; HomeTeamID = "T02"; AwayTeamID = "T06"; HomeScore = 2; AwayScore = 1; Attendance = 60277; Referee = "John Brooks"; Venue = "Anfield" }
    [PSCustomObject]@{ MatchID = "M17"; MatchDate = "2024-10-27"; Matchweek = 9; HomeTeamID = "T03"; AwayTeamID = "T02"; HomeScore = 2; AwayScore = 2; Attendance = 60383; Referee = "Anthony Taylor"; Venue = "Emirates Stadium" }
    [PSCustomObject]@{ MatchID = "M18"; MatchDate = "2024-11-02"; Matchweek = 10; HomeTeamID = "T07"; AwayTeamID = "T03"; HomeScore = 1; AwayScore = 0; Attendance = 52249; Referee = "John Brooks"; Venue = "St James' Park" }
    [PSCustomObject]@{ MatchID = "M19"; MatchDate = "2024-11-03"; Matchweek = 10; HomeTeamID = "T08"; AwayTeamID = "T06"; HomeScore = 1; AwayScore = 1; Attendance = 73631; Referee = "Robert Jones"; Venue = "Old Trafford" }
    [PSCustomObject]@{ MatchID = "M20"; MatchDate = "2024-11-10"; Matchweek = 11; HomeTeamID = "T06"; AwayTeamID = "T03"; HomeScore = 1; AwayScore = 1; Attendance = 39780; Referee = "Michael Oliver"; Venue = "Stamford Bridge" }
    [PSCustomObject]@{ MatchID = "M21"; MatchDate = "2024-11-23"; Matchweek = 12; HomeTeamID = "T01"; AwayTeamID = "T05"; HomeScore = 0; AwayScore = 4; Attendance = 52418; Referee = "Paul Tierney"; Venue = "Etihad Stadium" }
    [PSCustomObject]@{ MatchID = "M22"; MatchDate = "2024-11-24"; Matchweek = 12; HomeTeamID = "T04"; AwayTeamID = "T07"; HomeScore = 2; AwayScore = 1; Attendance = 41800; Referee = "Jarred Gillett"; Venue = "Villa Park" }
    [PSCustomObject]@{ MatchID = "M23"; MatchDate = "2024-12-01"; Matchweek = 13; HomeTeamID = "T02"; AwayTeamID = "T01"; HomeScore = 2; AwayScore = 0; Attendance = 60320; Referee = "Anthony Taylor"; Venue = "Anfield" }
    [PSCustomObject]@{ MatchID = "M24"; MatchDate = "2024-12-04"; Matchweek = 14; HomeTeamID = "T03"; AwayTeamID = "T08"; HomeScore = 2; AwayScore = 0; Attendance = 60290; Referee = "Michael Oliver"; Venue = "Emirates Stadium" }
)
$matches | Export-Csv -Path ".\data\Fact_Matches.csv" -NoTypeInformation -Encoding UTF8

# 4. Fact Team Match Stats (2 rows per match: Home and Away)
$teamMatchStats = @()
foreach ($m in $matches) {
    # Determine result
    $hPoints = 0; $aPoints = 0
    $hRes = "Draw"; $aRes = "Draw"
    if ($m.HomeScore -gt $m.AwayScore) {
        $hPoints = 3; $aPoints = 0; $hRes = "Win"; $aRes = "Loss"
    } elseif ($m.HomeScore -lt $m.AwayScore) {
        $hPoints = 0; $aPoints = 3; $hRes = "Loss"; $aRes = "Win"
    } else {
        $hPoints = 1; $aPoints = 1; $hRes = "Draw"; $aRes = "Draw"
    }

    # Generate realistic match stats
    $rnd = [Random]::new($m.Matchweek * 13 + [int]$m.HomeScore * 7 + [int]$m.AwayScore * 5)
    $hPoss = 42 + ($rnd.Next(0, 18))
    $aPoss = 100 - $hPoss
    $hShots = 9 + $rnd.Next(0, 11) + $m.HomeScore * 2
    $aShots = 7 + $rnd.Next(0, 10) + $m.AwayScore * 2
    $hSOT = [Math]::Max([int]$m.HomeScore, [int]($hShots * (0.35 + ($rnd.NextDouble() * 0.2))))
    $aSOT = [Math]::Max([int]$m.AwayScore, [int]($aShots * (0.35 + ($rnd.NextDouble() * 0.2))))
    $hxG = [Math]::Round(($m.HomeScore * 0.65) + ($hShots * 0.07) + ($rnd.NextDouble() * 0.4), 2)
    $axG = [Math]::Round(($m.AwayScore * 0.65) + ($aShots * 0.07) + ($rnd.NextDouble() * 0.4), 2)
    $hPasses = [int]($hPoss * 9.5 + $rnd.Next(-30, 40))
    $aPasses = [int]($aPoss * 9.5 + $rnd.Next(-30, 40))
    $hPassAcc = [Math]::Round(81 + ($rnd.NextDouble() * 10), 1)
    $aPassAcc = [Math]::Round(79 + ($rnd.NextDouble() * 10), 1)
    $hFouls = 8 + $rnd.Next(0, 7)
    $aFouls = 9 + $rnd.Next(0, 8)
    $hYellow = [int]($hFouls / 4.5)
    $aYellow = [int]($aFouls / 4.0)
    $hCorners = 3 + $rnd.Next(0, 6)
    $aCorners = 2 + $rnd.Next(0, 6)

    # Home record
    $teamMatchStats += [PSCustomObject]@{
        StatID = "$($m.MatchID)_H"
        MatchID = $m.MatchID
        TeamID = $m.HomeTeamID
        OpponentTeamID = $m.AwayTeamID
        IsHome = "Home"
        GoalsFor = $m.HomeScore
        GoalsAgainst = $m.AwayScore
        Result = $hRes
        Points = $hPoints
        PossessionPct = $hPoss
        Shots = $hShots
        ShotsOnTarget = $hSOT
        ExpectedGoals_xG = $hxG
        Passes = $hPasses
        PassAccuracyPct = $hPassAcc
        Fouls = $hFouls
        YellowCards = $hYellow
        Corners = $hCorners
    }

    # Away record
    $teamMatchStats += [PSCustomObject]@{
        StatID = "$($m.MatchID)_A"
        MatchID = $m.MatchID
        TeamID = $m.AwayTeamID
        OpponentTeamID = $m.HomeTeamID
        IsHome = "Away"
        GoalsFor = $m.AwayScore
        GoalsAgainst = $m.HomeScore
        Result = $aRes
        Points = $aPoints
        PossessionPct = $aPoss
        Shots = $aShots
        ShotsOnTarget = $aSOT
        ExpectedGoals_xG = $axG
        Passes = $aPasses
        PassAccuracyPct = $aPassAcc
        Fouls = $aFouls
        YellowCards = $aYellow
        Corners = $aCorners
    }
}
$teamMatchStats | Export-Csv -Path ".\data\Fact_TeamMatchStats.csv" -NoTypeInformation -Encoding UTF8

# 5. Fact Player Match Performance
$playerStats = @()
$statCounter = 1

foreach ($m in $matches) {
    # Get active players for both teams
    $hPlayers = $players | Where-Object { $_.TeamID -eq $m.HomeTeamID }
    $aPlayers = $players | Where-Object { $_.TeamID -eq $m.AwayTeamID }

    $allMatchPlayers = @(
        @{ Players = $hPlayers; TeamScore = $m.HomeScore; Conc = $m.AwayScore; TeamID = $m.HomeTeamID; Opp = $m.AwayTeamID },
        @{ Players = $aPlayers; TeamScore = $m.AwayScore; Conc = $m.HomeScore; TeamID = $m.AwayTeamID; Opp = $m.HomeTeamID }
    )

    foreach ($group in $allMatchPlayers) {
        $goalsRemaining = [int]$group.TeamScore
        $tPlayers = $group.Players
        $tID = $group.TeamID

        foreach ($p in $tPlayers) {
            $mins = 90
            $pGoals = 0
            $pAssists = 0
            $shots = 0
            $sot = 0
            $passes = 0
            $passAcc = 0.0
            $tackles = 0
            $interceptions = 0
            $saves = 0
            $rating = 6.5
            $distKm = 10.2

            if ($p.Position -eq "Goalkeeper") {
                $saves = [Math]::Max(1, [int](3 + ($group.Conc * 0.8)))
                $passes = 28 + [int]($p.PlayerID.Substring(1)) % 10
                $passAcc = 74.5
                $rating = [Math]::Round(6.4 + ($saves * 0.25) - ($group.Conc * 0.35), 1)
                $distKm = 4.8
            } elseif ($p.Position -eq "Defender") {
                $passes = 58 + [int]($p.PlayerID.Substring(1)) % 20
                $passAcc = 88.0 + ([int]($p.PlayerID.Substring(1)) % 5)
                $tackles = 2 + [int]($p.PlayerID.Substring(1)) % 4
                $interceptions = 1 + [int]($p.PlayerID.Substring(1)) % 3
                $distKm = 9.8
                $rating = [Math]::Round(6.8 + ($tackles * 0.15) - ($group.Conc * 0.2), 1)
            } elseif ($p.Position -eq "Midfielder") {
                $passes = 64 + [int]($p.PlayerID.Substring(1)) % 25
                $passAcc = 86.5 + ([int]($p.PlayerID.Substring(1)) % 6)
                $tackles = 2 + [int]($p.PlayerID.Substring(1)) % 3
                $interceptions = 1 + [int]($p.PlayerID.Substring(1)) % 3
                $shots = 1 + [int]($p.PlayerID.Substring(1)) % 3
                $sot = [int]($shots * 0.5)
                $distKm = 11.5
                # Assist probability
                if ($goalsRemaining -gt 0 -and ($p.PlayerID -in @("P002", "P003", "P007", "P015", "P027", "P031", "P043"))) {
                    $pAssists = 1
                }
                $rating = [Math]::Round(6.9 + ($pAssists * 0.6) + ($shots * 0.1), 1)
            } elseif ($p.Position -eq "Forward") {
                $shots = 2 + [int]($p.PlayerID.Substring(1)) % 4
                $sot = [Math]::Max(1, [int]($shots * 0.6))
                $passes = 22 + [int]($p.PlayerID.Substring(1)) % 12
                $passAcc = 78.0
                $distKm = 10.4
                if ($goalsRemaining -gt 0) {
                    $pGoals = [Math]::Min($goalsRemaining, [Math]::Max(1, [int]($goalsRemaining / 2)))
                    $goalsRemaining -= $pGoals
                }
                $rating = [Math]::Round(6.6 + ($pGoals * 0.8) + ($shots * 0.1), 1)
            }

            # Clamp rating between 5.5 and 9.8
            $rating = [Math]::Min(9.8, [Math]::Max(5.5, $rating))

            $playerStats += [PSCustomObject]@{
                PerfID = "PF" + ("{0:D4}" -f $statCounter)
                MatchID = $m.MatchID
                PlayerID = $p.PlayerID
                TeamID = $tID
                MinutesPlayed = $mins
                Goals = $pGoals
                Assists = $pAssists
                Shots = $shots
                ShotsOnTarget = $sot
                PassesAttempted = $passes
                PassCompletionPct = $passAcc
                TacklesWon = $tackles
                Interceptions = $interceptions
                Saves = $saves
                DistanceCovered_km = $distKm
                MatchRating = $rating
            }
            $statCounter++
        }
    }
}
$playerStats | Export-Csv -Path ".\data\Fact_PlayerMatchPerformance.csv" -NoTypeInformation -Encoding UTF8

# 6. Dim Date Table for time intelligence
$dates = @()
$startDate = [DateTime]::Parse("2024-08-01")
$endDate = [DateTime]::Parse("2024-12-31")
$curr = $startDate
while ($curr -le $endDate) {
    $dates += [PSCustomObject]@{
        Date = $curr.ToString("yyyy-MM-dd")
        Year = $curr.Year
        Month = $curr.Month
        MonthName = $curr.ToString("MMMM")
        MonthYear = $curr.ToString("MMM yyyy")
        Quarter = "Q" + [Math]::Ceiling($curr.Month / 3.0)
        DayOfWeek = $curr.DayOfWeek.ToString()
        DayOfMonth = $curr.Day
        IsWeekend = if ($curr.DayOfWeek -in @([DayOfWeek]::Saturday, [DayOfWeek]::Sunday)) { "Weekend" } else { "Weekday" }
    }
    $curr = $curr.AddDays(1)
}
$dates | Export-Csv -Path ".\data\Dim_Date.csv" -NoTypeInformation -Encoding UTF8

Write-Host "All 5 core CSV files created successfully under .\data\"
