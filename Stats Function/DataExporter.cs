using System.Linq.Expressions;
using ClosedXML.Excel;

namespace StatsAnalyzer
{
    public class DataExporter
    {
        public static void ClearEmptyCells(String filePath)
        {
            var toDelete = new XLWorkbook(filePath);
            var playerStatsDoc = toDelete.Worksheet(1);

            foreach (var cell in playerStatsDoc.RangeUsed()!.Cells())
            {
                if (cell.Value.ToString() == "todelete")
                {
                    cell.Clear();
                }
            }

            toDelete.SaveAs(filePath);
        }

        public static void SaveRoundsGaps(List<RoundsGaps> roundsGap)
        {
            var gapsDoc = new XLWorkbook();
            var gapsSheet = gapsDoc.AddWorksheet("Round Gaps");

            gapsSheet.Column("F").Style.NumberFormat.Format = "mm/dd/yyyy";
            gapsSheet.Cell(1, 1).InsertData(roundsGap);

            gapsSheet.Sort(2, XLSortOrder.Descending);
            gapsDoc.SaveAs("..\\..\\..\\Stats Sheet\\Round Gaps.xlsx");
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine("Round Gaps are now compiled!");
        }
        public static void SaveRoundParticipations(List<RoundGapSheet> roundGapSheetList, String round, List<DateTime> seasonDateList,
            List<int> seasonGapList, List<String> seasonNumberList)
        {
            var gapsDoc = new XLWorkbook();
            var gapsSheet = gapsDoc.AddWorksheet("Round Gaps");

            gapsSheet.Row(1).Style.NumberFormat.Format = "mm/dd/yyyy";
            gapsSheet.Cell(1, 5).InsertData(seasonDateList, transpose: true);
            gapsSheet.Cell(2, 6).InsertData(seasonGapList, transpose: true);
            gapsSheet.Cell(3, 5).InsertData(seasonNumberList, transpose: true);
            int currentRow = 4;
            foreach (var player in roundGapSheetList)
            {
                gapsSheet.Cell(currentRow, 1).Value = player.Number;
                gapsSheet.Cell(currentRow, 2).Value = player.Player;
                gapsSheet.Cell(currentRow, 3).Value = player.SeasonJoined;
                gapsSheet.Cell(currentRow, 4).Value = player.TotalPlayed;
                gapsSheet.Cell(currentRow, 5).InsertData(player.Participations, transpose: true);
                currentRow++;
            }

            if (round == "???")
            {
                round = "3 Question Marks";
            }

            gapsDoc.SaveAs("..\\..\\..\\Stats Sheet\\Round Gaps\\" + round + ".xlsx");
            Console.ForegroundColor = ConsoleColor.Green;
        }
        public static void SaveGlobalGaps(List<GlobalGaps> globalGap)
        {
            var gapsDoc = new XLWorkbook();
            var gapsSheet = gapsDoc.AddWorksheet("Global Gaps");

            gapsSheet.Column("E").Style.NumberFormat.Format = "mm/dd/yyyy";
            gapsSheet.Column("H").Style.NumberFormat.Format = "mm/dd/yyyy";
            gapsSheet.Cell(1, 1).InsertData(globalGap);

            gapsSheet.Sort(2, XLSortOrder.Descending);
            gapsDoc.SaveAs("..\\..\\..\\Stats Sheet\\Global Gaps.xlsx");
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine("Player Gaps are now compiled!");
        }

        public static void SavePlayerStats(List<PlayerStats> playerStats)
        {
            var statsDoc = new XLWorkbook();
            var statSheet = statsDoc.AddWorksheet("Player Stats");

            statSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            statSheet.Cell(1, 1).InsertData(playerStats);

            statsDoc.SaveAs("..\\..\\..\\Stats Sheet\\Player Stats.xlsx");
        }

        public static void SaveRoundList(List<RoundList> roundLists, List<PveCausesList> pveCausesLists, List<MethodList> methodLists, List<GamemodesList> gamemodesLists, List<TeamTypeList> teamTypeLists, List<RostersList> rostersLists, List<RostersList> rostersListsNR, String postFolder)
        {
            var roundListDoc = new XLWorkbook();

            //Making Round List Page
            var roundListSheet = roundListDoc.AddWorksheet("Round List");
            roundListSheet.Column("D").Style.NumberFormat.Format = "dd mmm, yyyy";
            roundListSheet.Cell(1, 1).InsertData(roundLists);
            roundListSheet.Sort(4, XLSortOrder.Ascending);

            //Making PvE List Page
            var pveListSheet = roundListDoc.AddWorksheet("PvE List");
            pveListSheet.Cell(1, 1).InsertData(pveCausesLists);
            pveListSheet.Sort(1, XLSortOrder.Ascending);
            pveListSheet.Sort(2, XLSortOrder.Descending);

            //Making Method List Page
            var methodListSheet = roundListDoc.AddWorksheet("Method List");
            methodListSheet.Cell(1, 1).InsertData(methodLists);
            methodListSheet.Sort(1, XLSortOrder.Ascending);
            methodListSheet.Sort(2, XLSortOrder.Descending);

            //Making Gamemode List Page
            var gamemodeListSheet = roundListDoc.AddWorksheet("Gamemode List");
            gamemodeListSheet.Cell(1, 1).InsertData(gamemodesLists);
            gamemodeListSheet.Sort(1, XLSortOrder.Ascending);
            gamemodeListSheet.Sort(2, XLSortOrder.Descending);

            //Making Team Type List Page
            var teamTypeListSheet = roundListDoc.AddWorksheet("Team Type List");
            teamTypeListSheet.Cell(1, 1).InsertData(teamTypeLists);
            teamTypeListSheet.Sort(1, XLSortOrder.Ascending);
            teamTypeListSheet.Sort(2, XLSortOrder.Descending);

            //Making All Rosters Page
            var allRostersSheet = roundListDoc.AddWorksheet("All Rosters");
            allRostersSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            int currentRow = 1;
            foreach (var round in rostersLists)
            {
                allRostersSheet.Cell(currentRow, 1).Value = round.Round;
                allRostersSheet.Cell(currentRow, 2).Value = round.Season;
                allRostersSheet.Cell(currentRow, 3).Value = round.Date;
                allRostersSheet.Cell(currentRow, 4).InsertData(round.Roster, transpose: true);
                currentRow++;
            }
            allRostersSheet.Sort(3, XLSortOrder.Ascending);

            //Making NR All Rosters Page
            var allRostersNRSheet = roundListDoc.AddWorksheet("All Rosters (NR)");
            allRostersNRSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            int currentRowNR = 1;
            foreach (var round in rostersListsNR)
            {
                allRostersNRSheet.Cell(currentRowNR, 1).Value = round.Round;
                allRostersNRSheet.Cell(currentRowNR, 2).Value = round.Season;
                allRostersNRSheet.Cell(currentRowNR, 3).Value = round.Date;
                round.Roster.Sort();
                allRostersNRSheet.Cell(currentRowNR, 4).InsertData(round.Roster, transpose: true);
                currentRowNR++;
            }
            allRostersNRSheet.Sort(3, XLSortOrder.Ascending);

            roundListDoc.SaveAs("..\\..\\..\\Stats Sheet\\" + postFolder + "\\Round_List.xlsx");
        }

        public static void SaveGlobalStats(List<GlobalStats> globalStatsList, List<KillRecords> killRecordsList, 
        List<RostersList> rostersLists, List<RostersList> rostersListsNR, List<RoundDebut> roundDebutsList, List<RoundDebut> roundDebutsListNR,
        String postFolder)
        {
            var globalStatsDoc = new XLWorkbook();

            //Global Stats
            var globalStatsSheet = globalStatsDoc.AddWorksheet("Global Stats");
            globalStatsSheet.Cell(1, 1).InsertData(globalStatsList);
            globalStatsSheet.Sort(1, XLSortOrder.Ascending);

            //Normalized Global Stats
            List<GlobalStatsNormalized> globalStatsNormalizedList = [];
            foreach (var player in globalStatsList)
            {
                globalStatsNormalizedList.Add(new GlobalStatsNormalized(player.Player, player.SeasonsPlayed, player.Wins, player.Alives, 
                player.RunnerUps, player.Kills, player.TopFrags, player.PveDeaths, player.FirstBloods, player.FirstDeaths, player.Ironmans, 
                player.FirstDamages, player.Deaths, player.TotalUniques, player.KDR, player.KPR));
            }
            foreach (var player in globalStatsNormalizedList)
            {
                double seasons = player.SeasonsPlayed;

                player.Wins /= seasons;
                player.Alives /= seasons;
                player.RunnerUps /= seasons;
                player.Kills /= seasons;
                player.TopFrags /= seasons;
                player.PveDeaths /= seasons;
                player.FirstBloods /= seasons;
                player.FirstDeaths /= seasons;
                player.Ironmans /= seasons;
                player.FirstDamages /= seasons;
                player.Deaths /= seasons;
                player.TotalUniques /= seasons;
            }

            var globalStatsNormalizedSheet = globalStatsDoc.AddWorksheet("Global Stats (Normalized)");
            globalStatsNormalizedSheet.Cell(1, 1).InsertData(globalStatsNormalizedList);
            globalStatsNormalizedSheet.Sort(1, XLSortOrder.Ascending);

            //Making Debutant List
            foreach (var round in rostersLists)
            {                
                foreach (var debut in roundDebutsList)
                {
                    if (debut.Round == round.Round && debut.Season == round.Season)
                    {
                        round.TotalDebutants += 1;
                        round.Debutants.Add(debut.Player);
                    }
                }
            }

            var debutantSheet = globalStatsDoc.AddWorksheet("Debutant List");
            debutantSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            int currentRow = 1;

            foreach (var round in rostersLists)
            {                
                debutantSheet.Cell(currentRow, 1).Value = round.Round;
                debutantSheet.Cell(currentRow, 2).Value = round.Season;
                debutantSheet.Cell(currentRow, 3).Value = round.Date;
                debutantSheet.Cell(currentRow, 4).Value = round.TotalDebutants;
                round.Debutants.Sort();
                debutantSheet.Cell(currentRow, 5).InsertData(round.Debutants, transpose: true);
                currentRow++;
            }
            debutantSheet.Sort(3, XLSortOrder.Ascending);

            //Making Debutant List (NR)
            foreach (var round in rostersListsNR)
            {                
                foreach (var debut in roundDebutsListNR)
                {
                    if (debut.Round == round.Round && debut.Season == round.Season)
                    {
                        round.TotalDebutants += 1;
                        round.Debutants.Add(debut.Player);
                    }
                }
            }

            var debutantSheetNR = globalStatsDoc.AddWorksheet("Debutant List (No NR)");
            debutantSheetNR.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            int currentRowNR = 1;

            foreach (var round in rostersListsNR)
            {                
                debutantSheetNR.Cell(currentRowNR, 1).Value = round.Round;
                debutantSheetNR.Cell(currentRowNR, 2).Value = round.Season;
                debutantSheetNR.Cell(currentRowNR, 3).Value = round.Date;
                debutantSheetNR.Cell(currentRowNR, 4).Value = round.TotalDebutants;
                round.Debutants.Sort();
                debutantSheetNR.Cell(currentRowNR, 5).InsertData(round.Debutants, transpose: true);
                currentRowNR++;
            }
            debutantSheetNR.Sort(3, XLSortOrder.Ascending);

            //Kill Records
            var killRecordSheet = globalStatsDoc.AddWorksheet("Kill Records");
            killRecordSheet.Cell(1, 1).InsertData(killRecordsList);
            killRecordSheet.Sort(1, XLSortOrder.Ascending);

            globalStatsDoc.SaveAs("..\\..\\..\\Stats Sheet\\" + postFolder + "\\Global_Stats.xlsx");
        }

        public static void SaveYearlyStats(List<GlobalStats> globalStatsList, String postFolder)
        {
            var globalStatsDoc = new XLWorkbook();

            foreach (var player in globalStatsList)
            {

            }

            //Normalized Global Stats
            var globalStatsNormalizedSheet = globalStatsDoc.AddWorksheet("Global Stats (Normalized)");
            globalStatsNormalizedSheet.Cell(1, 1).InsertData(globalStatsList);
            globalStatsNormalizedSheet.Sort(1, XLSortOrder.Ascending);

            globalStatsDoc.SaveAs("..\\..\\..\\Stats Sheet\\" + postFolder + "\\Yearly_Stats.xlsx");
        }

        public static void SaveTriviaStats(List<GlobalStats> globalStatsList, List<RoundList> roundLists, List<RostersList> rostersLists, 
        List<KillsList> killsLists, List<TeamsList> teamsLists, List<IronmanFDList> firstDamageLists, List<IronmanFDList> ironmanLists, 
        List<StatsList> pveDeathLists, List<StatsList> firstDeathLists, List<StatsList> firstBloodLists, List<StatsList> topFragLists, 
        List<StatsList> runnerUpLists, List<StatsList> aliveLists, List<StatsList> winLists, List<TeammatesList> teammatesList,
        List<VersionList> versionList, List<EpisodeList> episodeList, String postFolder)
        {
            var globalStatsDoc = new XLWorkbook();
            globalStatsList.Sort((x, y) => x.Player.CompareTo(y.Player));

            killsLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            firstDamageLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            ironmanLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            pveDeathLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            firstDeathLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            firstBloodLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            topFragLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            runnerUpLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            aliveLists.Sort((x, y) => x.Date.CompareTo(y.Date));
            winLists.Sort((x, y) => x.Date.CompareTo(y.Date));



            //rounds analysed
            int roundsTotal = roundLists.Count;

            //seasons analysed
            int seasonsTotal = rostersLists.Count;

            //unique players
            int uniquePlayers = globalStatsList.Count;

            //stats gap

            (String player, int value) leastWins = ("", int.MaxValue);
            (String player, int value) leastAlives = ("", int.MaxValue);
            (String player, int value) leastRunnerUps = ("", int.MaxValue);
            (String player, int value) leastKills = ("", int.MaxValue);
            (String player, int value) leastTopFrags = ("", int.MaxValue);
            (String player, int value) leastPveDeaths = ("", int.MaxValue);
            (String player, int value) leastFirstBloods = ("", int.MaxValue);
            (String player, int value) leastFirstDeaths = ("", int.MaxValue);
            (String player, int value) leastIronmans = ("", int.MaxValue);
            (String player, int value) leastFirstDamages = ("", int.MaxValue);
            (String player, double value) lowestKDR = ("", double.MaxValue);

            (String player, int value) noWins = ("", 0);
            (String player, int value) noAlives = ("", 0);
            (String player, int value) noRunnerUps = ("", 0);
            (String player, int value) noKills = ("", 0);
            (String player, int value) noTopFrags = ("", 0);
            (String player, int value) noPveDeaths = ("", 0);
            (String player, int value) noFirstBloods = ("", 0);
            (String player, int value) noFirstDeaths = ("", 0);
            (String player, int value) noIronmans = ("", 0);
            (String player, int value) noFirstDamages = ("", 0);
            (String player, int value) noDeaths = ("", 0);

            foreach (var player in globalStatsList)
            {
                //100+ Rounds played, least Wins,Alives,Kills,Top Frags,PvE deaths,FB,FD,Iron,Damage,KDR
                if (player.SeasonsPlayed >= 100)
                {
                    if (player.Wins < leastWins.value)
                    {
                        leastWins = (player.Player, player.Wins);
                    } else if (player.Wins == leastWins.value)
                    {
                        leastWins = (leastWins.player + ", " + player.Player, player.Wins);
                    }

                    if (player.Alives < leastAlives.value)
                    {
                        leastAlives = (player.Player, player.Alives);
                    } else if (player.Alives == leastAlives.value)
                    {
                        leastAlives = (leastAlives.player + ", " + player.Player, player.Alives);
                    }

                    if (player.RunnerUps < leastRunnerUps.value)
                    {
                        leastRunnerUps = (player.Player, player.RunnerUps);
                    } else if (player.RunnerUps == leastRunnerUps.value)
                    {
                        leastRunnerUps = (leastRunnerUps.player + ", " + player.Player, player.RunnerUps);
                    }

                    if (player.Kills < leastKills.value)
                    {
                        leastKills = (player.Player, player.Kills);
                    } else if (player.Kills == leastKills.value)
                    {
                        leastKills = (leastKills.player + ", " + player.Player, player.Kills);
                    }

                    if (player.TopFrags < leastTopFrags.value)
                    {
                        leastTopFrags = (player.Player, player.TopFrags);
                    } else if (player.TopFrags == leastTopFrags.value)
                    {
                        leastTopFrags = (leastTopFrags.player + ", " + player.Player, player.TopFrags);
                    }

                    if (player.PveDeaths < leastPveDeaths.value)
                    {
                        leastPveDeaths = (player.Player, player.PveDeaths);
                    } else if (player.PveDeaths == leastPveDeaths.value)
                    {
                        leastPveDeaths = (leastPveDeaths.player + ", " + player.Player, player.PveDeaths);
                    }

                    if (player.FirstBloods < leastFirstBloods.value)
                    {
                        leastFirstBloods = (player.Player, player.FirstBloods);
                    } else if (player.FirstBloods == leastFirstBloods.value)
                    {
                        leastFirstBloods = (leastFirstBloods.player + ", " + player.Player, player.FirstBloods);
                    }

                    if (player.FirstDeaths < leastFirstDeaths.value)
                    {
                        leastFirstDeaths = (player.Player, player.FirstDeaths);
                    } else if (player.FirstDeaths == leastFirstDeaths.value)
                    {
                        leastFirstDeaths = (leastFirstDeaths.player + ", " + player.Player, player.FirstDeaths);
                    }

                    if (player.Ironmans < leastIronmans.value)
                    {
                        leastIronmans = (player.Player, player.Ironmans);
                    } else if (player.Ironmans == leastIronmans.value)
                    {
                        leastIronmans = (leastIronmans.player + ", " + player.Player, player.Ironmans);
                    }

                    if (player.FirstDamages < leastFirstDamages.value)
                    {
                        leastFirstDamages = (player.Player, player.FirstDamages);
                    } else if (player.FirstDamages == leastFirstDamages.value)
                    {
                        leastFirstDamages = (leastFirstDamages.player + ", " + player.Player, player.FirstDamages);
                    }

                    if (player.KDR < lowestKDR.value)
                    {
                        lowestKDR = (player.Player, player.KDR);
                    } else if (player.KDR == lowestKDR.value)
                    {
                        lowestKDR = (lowestKDR.player + ", " + player.Player, player.KDR);
                    }
                }

                //Most seasons without a win,alive,runner up,kill, topfrag, pvedeath, firstblood, firstdeath, ironman, first damage, death
                if (player.Wins == 0 && player.SeasonsPlayed > noWins.value)
                {
                    noWins = (player.Player, player.SeasonsPlayed);
                } else if (player.Wins == 0 && player.SeasonsPlayed == noWins.value)
                {
                    noWins = (noWins.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.Alives == 0 && player.SeasonsPlayed > noAlives.value)
                {
                    noAlives = (player.Player, player.SeasonsPlayed);
                } else if (player.Alives == 0 && player.SeasonsPlayed == noAlives.value)
                {
                    noAlives = (noAlives.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.RunnerUps == 0 && player.SeasonsPlayed > noRunnerUps.value)
                {
                    noRunnerUps = (player.Player, player.SeasonsPlayed);
                } else if (player.RunnerUps == 0 && player.SeasonsPlayed == noRunnerUps.value)
                {
                    noRunnerUps = (noRunnerUps.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.Kills == 0 && player.SeasonsPlayed > noKills.value)
                {
                    noKills = (player.Player, player.SeasonsPlayed);
                } else if (player.Kills == 0 && player.SeasonsPlayed == noKills.value)
                {
                    noKills = (noKills.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.TopFrags == 0 && player.SeasonsPlayed > noTopFrags.value)
                {
                    noTopFrags = (player.Player, player.SeasonsPlayed);
                } else if (player.TopFrags == 0 && player.SeasonsPlayed == noTopFrags.value)
                {
                    noTopFrags = (noTopFrags.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.PveDeaths == 0 && player.SeasonsPlayed > noPveDeaths.value)
                {
                    noPveDeaths = (player.Player, player.SeasonsPlayed);
                } else if (player.PveDeaths == 0 && player.SeasonsPlayed == noPveDeaths.value)
                {
                    noPveDeaths = (noPveDeaths.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.FirstBloods == 0 && player.SeasonsPlayed > noFirstBloods.value)
                {
                    noFirstBloods = (player.Player, player.SeasonsPlayed);
                } else if (player.FirstBloods == 0 && player.SeasonsPlayed == noFirstBloods.value)
                {
                    noFirstBloods = (noFirstBloods.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.FirstDeaths == 0 && player.SeasonsPlayed > noFirstDeaths.value)
                {
                    noFirstDeaths = (player.Player, player.SeasonsPlayed);
                } else if (player.FirstDeaths == 0 && player.SeasonsPlayed == noFirstDeaths.value)
                {
                    noFirstDeaths = (noFirstDeaths.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.Ironmans == 0 && player.SeasonsPlayed > noIronmans.value)
                {
                    noIronmans = (player.Player, player.SeasonsPlayed);
                } else if (player.Ironmans == 0 && player.SeasonsPlayed == noIronmans.value)
                {
                    noIronmans = (noIronmans.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.FirstDamages == 0 && player.SeasonsPlayed > noFirstDamages.value)
                {
                    noFirstDamages = (player.Player, player.SeasonsPlayed);
                } else if (player.FirstDamages == 0 && player.SeasonsPlayed == noFirstDamages.value)
                {
                    noFirstDamages = (noFirstDamages.player + ", " + player.Player, player.SeasonsPlayed);
                }

                if (player.Deaths == 0 && player.SeasonsPlayed > noDeaths.value)
                {
                    noDeaths = (player.Player, player.SeasonsPlayed);
                } else if (player.Deaths == 0 && player.SeasonsPlayed == noDeaths.value)
                {
                    noDeaths = (noDeaths.player + ", " + player.Player, player.SeasonsPlayed);
                }
            }

            //Stats Gap
            List<StatsGaps> killGapList = [];
            List<StatsGaps> firstDamageGapList = [];
            List<StatsGaps> ironmanGapList = [];
            List<StatsGaps> pveDeathsGapList = [];
            List<StatsGaps> firstDeathGapList = [];
            List<StatsGaps> firstBloodGapList = [];
            List<StatsGaps> topFragsGapList = [];
            List<StatsGaps> runnerUpsGapList = [];
            List<StatsGaps> aliveGapList = [];
            List<StatsGaps> winsGapList = [];

            StatsGapsCalculator.CalculateKillGaps(killGapList, globalStatsList, killsLists);

            StatsGapsCalculator.CalculateIronmanFDGaps(firstDamageGapList, globalStatsList, firstDamageLists);

            StatsGapsCalculator.CalculateIronmanFDGaps(ironmanGapList, globalStatsList, ironmanLists);

            StatsGapsCalculator.CalculateStatsGaps(pveDeathsGapList, globalStatsList, pveDeathLists);

            StatsGapsCalculator.CalculateStatsGaps(firstDeathGapList, globalStatsList, firstDeathLists);

            StatsGapsCalculator.CalculateStatsGaps(firstBloodGapList, globalStatsList, firstBloodLists);

            StatsGapsCalculator.CalculateStatsGaps(topFragsGapList, globalStatsList, topFragLists);

            StatsGapsCalculator.CalculateStatsGaps(runnerUpsGapList, globalStatsList, runnerUpLists);

            StatsGapsCalculator.CalculateStatsGaps(aliveGapList, globalStatsList, aliveLists);

            StatsGapsCalculator.CalculateStatsGaps(winsGapList, globalStatsList, winLists);

            var topKillGap = killGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topFirstDamageGap = firstDamageGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topIronmanGap = ironmanGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topPveDeathsGap = pveDeathsGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topFirstDeathGap = firstDeathGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topFirstBloodGap = firstBloodGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topTopFragsGap = topFragsGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topRunnerUpsGap = runnerUpsGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topAliveGap = aliveGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            var topWinsGap = winsGapList
            .OrderByDescending(p => p.DayGap)
            .ThenBy(p => p.EndDate)
            .Take(10)
            .ToList();

            //Top 10 ironman/fd time
            var topIronman = ironmanLists
            .OrderByDescending(p => p.Time)
            .ThenBy(p => p.Date)
            .Take(10)
            .ToList();

            var topFirstDamage = firstDamageLists
            .OrderByDescending(p => p.Time)
            .ThenBy(p => p.Date)
            .Take(10)
            .ToList();

            //Color Stats
            Dictionary<String, int> colorCounts = [];

            foreach (var team in teamsLists)
            {
                if (colorCounts.ContainsKey(team.TeamColor))
                {
                    colorCounts[team.TeamColor] += 1; 
                } else
                {
                    colorCounts.Add(team.TeamColor, 1);
                }
            }

            //Trivia Stats
            var triviaStatsSheet = globalStatsDoc.AddWorksheet("Trivia Stats");
            triviaStatsSheet.Cell(1, 2).SetValue(roundsTotal.ToString());
            triviaStatsSheet.Cell(2, 2).SetValue(seasonsTotal.ToString());
            triviaStatsSheet.Cell(3, 2).SetValue(uniquePlayers.ToString());
            triviaStatsSheet.Cell(5, 2).SetValue(leastWins.player + " (" + leastWins.value + ")");
            triviaStatsSheet.Cell(6, 2).SetValue(leastAlives.player + " (" + leastAlives.value + ")");
            triviaStatsSheet.Cell(7, 2).SetValue(leastRunnerUps.player + " (" + leastRunnerUps.value + ")");
            triviaStatsSheet.Cell(8, 2).SetValue(leastKills.player + " (" + leastKills.value + ")");
            triviaStatsSheet.Cell(9, 2).SetValue(leastTopFrags.player + " (" + leastTopFrags.value + ")");
            triviaStatsSheet.Cell(10, 2).SetValue(leastPveDeaths.player + " (" + leastPveDeaths.value + ")");
            triviaStatsSheet.Cell(11, 2).SetValue(leastFirstBloods.player + " (" + leastFirstBloods.value + ")");
            triviaStatsSheet.Cell(12, 2).SetValue(leastFirstDeaths.player + " (" + leastFirstDeaths.value + ")");
            triviaStatsSheet.Cell(13, 2).SetValue(leastIronmans.player + " (" + leastIronmans.value + ")");
            triviaStatsSheet.Cell(14, 2).SetValue(leastFirstDamages.player + " (" + leastFirstDamages.value + ")");
            triviaStatsSheet.Cell(15, 2).SetValue(lowestKDR.player + " (" + lowestKDR.value + ")");
            triviaStatsSheet.Cell(17, 2).SetValue(noWins.player + " (" + noWins.value + ")");
            triviaStatsSheet.Cell(18, 2).SetValue(noAlives.player + " (" + noAlives.value + ")");
            triviaStatsSheet.Cell(19, 2).SetValue(noRunnerUps.player + " (" + noRunnerUps.value + ")");
            triviaStatsSheet.Cell(20, 2).SetValue(noKills.player + " (" + noKills.value + ")");
            triviaStatsSheet.Cell(21, 2).SetValue(noTopFrags.player + " (" + noTopFrags.value + ")");
            triviaStatsSheet.Cell(22, 2).SetValue(noPveDeaths.player + " (" + noPveDeaths.value + ")");
            triviaStatsSheet.Cell(23, 2).SetValue(noFirstBloods.player + " (" + noFirstBloods.value + ")");
            triviaStatsSheet.Cell(24, 2).SetValue(noFirstDeaths.player + " (" + noFirstDeaths.value + ")");
            triviaStatsSheet.Cell(25, 2).SetValue(noIronmans.player + " (" + noIronmans.value + ")");
            triviaStatsSheet.Cell(26, 2).SetValue(noFirstDamages.player + " (" + noFirstDamages.value + ")");
            triviaStatsSheet.Cell(27, 2).SetValue(noDeaths.player + " (" + noDeaths.value + ")");
            triviaStatsSheet.Cell(29, 2).InsertData(topWinsGap);
            triviaStatsSheet.Cell(40, 2).InsertData(topAliveGap);
            triviaStatsSheet.Cell(51, 2).InsertData(topRunnerUpsGap);
            triviaStatsSheet.Cell(62, 2).InsertData(topKillGap);
            triviaStatsSheet.Cell(73, 2).InsertData(topTopFragsGap);
            triviaStatsSheet.Cell(84, 2).InsertData(topPveDeathsGap);
            triviaStatsSheet.Cell(95, 2).InsertData(topFirstBloodGap);
            triviaStatsSheet.Cell(106, 2).InsertData(topFirstDeathGap);
            triviaStatsSheet.Cell(117, 2).InsertData(topIronmanGap);
            triviaStatsSheet.Cell(128, 2).InsertData(topFirstDamageGap);
            triviaStatsSheet.Cell(139, 2).InsertData(topIronman);
            triviaStatsSheet.Cell(150, 2).InsertData(topFirstDamage);
            triviaStatsSheet.Cell(161, 2).InsertData(colorCounts);
            triviaStatsSheet.Cell(161, 5).InsertData(episodeList);
            triviaStatsSheet.Cell(161, 8).InsertData(teammatesList);
            triviaStatsSheet.Cell(161, 11).InsertData(versionList);

            globalStatsDoc.SaveAs("..\\..\\..\\Stats Sheet\\" + postFolder + "\\Trivia_Stats.xlsx");
        }

        public static void SaveCompiledStats(List<KillsList> killsLists, List<TeamsList> teamsLists, List<IronmanFDList> firstDamageLists, 
        List<IronmanFDList> ironmanLists, List<StatsList> pveDeathLists, List<StatsList> firstDeathLists, List<StatsList> firstBloodLists, 
        List<StatsList> topFragLists, List<StatsList> runnerUpLists, List<StatsList> aliveLists, List<StatsList> winLists, String postFolder)
        {
            var compiledStatsDoc = new XLWorkbook();

            //Making Kills Page
            var compiledKillsSheet = compiledStatsDoc.AddWorksheet("All Kills");
            compiledKillsSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledKillsSheet.Cell(1, 1).InsertData(killsLists);
            compiledKillsSheet.Sort(3, XLSortOrder.Ascending);

            //Making Teams Page
            var compiledTeamsSheet = compiledStatsDoc.AddWorksheet("All Teams");
            compiledTeamsSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledTeamsSheet.Cell(1, 1).InsertData(teamsLists);
            compiledTeamsSheet.Sort(3, XLSortOrder.Ascending);

            //First Damage list
            var compiledFirstDamageSheet = compiledStatsDoc.AddWorksheet("First Damage");
            compiledFirstDamageSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledFirstDamageSheet.Column("E").Style.NumberFormat.Format = "hh:mm:ss";
            compiledFirstDamageSheet.Cell(1, 1).InsertData(firstDamageLists);
            compiledFirstDamageSheet.Sort(3, XLSortOrder.Ascending);

            //Ironman list
            var compiledIronmanSheet = compiledStatsDoc.AddWorksheet("Ironman");
            compiledIronmanSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledIronmanSheet.Column("E").Style.NumberFormat.Format = "hh:mm:ss";
            compiledIronmanSheet.Cell(1, 1).InsertData(ironmanLists);
            compiledIronmanSheet.Sort(3, XLSortOrder.Ascending);

            //PvE Death list
            var compiledPveSheet = compiledStatsDoc.AddWorksheet("PvE Deaths");
            compiledPveSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledPveSheet.Cell(1, 1).InsertData(pveDeathLists);
            compiledPveSheet.Sort(3, XLSortOrder.Ascending);

            //First Death list
            var compiledFirstDeathSheet = compiledStatsDoc.AddWorksheet("First Death");
            compiledFirstDeathSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledFirstDeathSheet.Cell(1, 1).InsertData(firstDeathLists);
            compiledFirstDeathSheet.Sort(3, XLSortOrder.Ascending);

            //First Blood list
            var compiledFirstBloodSheet = compiledStatsDoc.AddWorksheet("First Blood");
            compiledFirstBloodSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledFirstBloodSheet.Cell(1, 1).InsertData(firstBloodLists);
            compiledFirstBloodSheet.Sort(3, XLSortOrder.Ascending);

            //Most Kills list
            var compiledTopFragsSheet = compiledStatsDoc.AddWorksheet("Top Frags");
            compiledTopFragsSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledTopFragsSheet.Cell(1, 1).InsertData(topFragLists);
            compiledTopFragsSheet.Sort(3, XLSortOrder.Ascending);

            //Runner Up list
            var compiledRunnerUpSheet = compiledStatsDoc.AddWorksheet("Runner Ups");
            compiledRunnerUpSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledRunnerUpSheet.Cell(1, 1).InsertData(runnerUpLists);
            compiledRunnerUpSheet.Sort(3, XLSortOrder.Ascending);

            //Alive list
            var compiledAliveSheet = compiledStatsDoc.AddWorksheet("Alive");
            compiledAliveSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledAliveSheet.Cell(1, 1).InsertData(aliveLists);
            compiledAliveSheet.Sort(3, XLSortOrder.Ascending);

            //Win list
            var compiledWinSheet = compiledStatsDoc.AddWorksheet("Wins");
            compiledWinSheet.Column("C").Style.NumberFormat.Format = "mm/dd/yyyy";
            compiledWinSheet.Cell(1, 1).InsertData(winLists);
            compiledWinSheet.Sort(3, XLSortOrder.Ascending);

            compiledStatsDoc.SaveAs("..\\..\\..\\Stats Sheet\\" + postFolder + "\\Stats_Compiled.xlsx");
        }

        public static void SaveTriviaStats(List<TriviaCount> triviaCounts)
        {
            var statsDoc = new XLWorkbook();
            var statSheet = statsDoc.AddWorksheet("Lava Kills");

            statSheet.Cell(1, 1).InsertData(triviaCounts);
            statSheet.Sort(2, XLSortOrder.Descending);

            statsDoc.SaveAs("..\\..\\..\\Stats Sheet\\Trivia Stats.xlsx");
        }
    }
}