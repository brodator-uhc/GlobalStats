using ClosedXML.Excel;

namespace StatsAnalyzer
{
    public class StatsGapsCalculator
    {
        public static void CalculateStatsGaps(List<StatsGaps> statGapList, List<GlobalStats> globalStatsList, List<StatsList> statsList)
        {
            //Gets a list of all players.
            Dictionary<String, int> allPlayers = [];
            foreach (GlobalStats player in globalStatsList)
            {
                allPlayers.Add(player.Player, player.SeasonsPlayed);
            }

            //Calculate if there's a gap between 2 seasons played.
            foreach (String player in allPlayers.Keys)
            {
                String lastRound = "Fake";
                String lastSeason = "1z";
                DateTime lastPlayed = new(2012, 1, 1);
                //Skips players with 1 round played.
                if (allPlayers[player] > 1)
                {
                    //Goes through every seasons and compares gaps of players.
                    foreach (StatsList stat in statsList)
                    {
                        String seasonRound = stat.Round;
                        String seasonNumber = stat.Season;
                        DateTime seasonDate = stat.Date;

                        if (stat.Stat == player)
                        {
                            if (lastPlayed != new DateTime(2012, 1, 1))
                            {
                                TimeSpan timeDiff = seasonDate - lastPlayed;
                                int gapDays = (int)timeDiff.TotalDays;
                                if (gapDays > 1095)
                                {
                                    String playerCompare = player;
                                    foreach (var playerGap in statGapList.ToList())
                                    {
                                        if (playerGap.DayGap == gapDays &&
                                            playerGap.StartRound == lastRound &&
                                            playerGap.StartSeason == lastSeason &&
                                            playerGap.EndRound == seasonRound &&
                                            playerGap.EndSeason == seasonNumber)
                                        {
                                            playerCompare = playerGap.Player + ", " + player;
                                            statGapList.Remove(playerGap);
                                        }
                                    }
                                    statGapList.Add(new StatsGaps(playerCompare, gapDays, lastRound, lastSeason, lastPlayed, seasonRound, seasonNumber, seasonDate));
                                }
                            }
                            lastRound = seasonRound;
                            lastSeason = seasonNumber;
                            lastPlayed = seasonDate;
                        }
                    }
                }
            }
        }

        public static void CalculateKillGaps(List<StatsGaps> statGapList, List<GlobalStats> globalStatsList, List<KillsList> killsList)
        {
            //Gets a list of all players.
            Dictionary<String, int> allPlayers = [];
            foreach (GlobalStats player in globalStatsList)
            {
                allPlayers.Add(player.Player, player.SeasonsPlayed);
            }

            //Calculate if there's a gap between 2 seasons played.
            foreach (String player in allPlayers.Keys)
            {
                String lastRound = "Fake";
                String lastSeason = "1z";
                DateTime lastPlayed = new(2012, 1, 1);
                //Skips players with 1 round played.
                if (allPlayers[player] > 1)
                {
                    //Goes through every seasons and compares gaps of players.
                    foreach (KillsList stat in killsList)
                    {
                        String seasonRound = stat.Round;
                        String seasonNumber = stat.Season;
                        DateTime seasonDate = stat.Date;

                        if (stat.Killer == player)
                        {
                            if (lastPlayed != new DateTime(2012, 1, 1))
                            {
                                TimeSpan timeDiff = seasonDate - lastPlayed;
                                int gapDays = (int)timeDiff.TotalDays;
                                if (gapDays > 1095)
                                {
                                    String playerCompare = player;
                                    foreach (var playerGap in statGapList.ToList())
                                    {
                                        if (playerGap.DayGap == gapDays &&
                                            playerGap.StartRound == lastRound &&
                                            playerGap.StartSeason == lastSeason &&
                                            playerGap.EndRound == seasonRound &&
                                            playerGap.EndSeason == seasonNumber)
                                        {
                                            playerCompare = playerGap.Player + ", " + player;
                                            statGapList.Remove(playerGap);
                                        }
                                    }
                                    statGapList.Add(new StatsGaps(playerCompare, gapDays, lastRound, lastSeason, lastPlayed, seasonRound, seasonNumber, seasonDate));
                                }
                            }
                            lastRound = seasonRound;
                            lastSeason = seasonNumber;
                            lastPlayed = seasonDate;
                        }
                    }
                }
            }
        }
        public static void CalculateIronmanFDGaps(List<StatsGaps> statGapList, List<GlobalStats> globalStatsList, List<IronmanFDList> ironmanFDList)
        {
            //Gets a list of all players.
            Dictionary<String, int> allPlayers = [];
            foreach (GlobalStats player in globalStatsList)
            {
                allPlayers.Add(player.Player, player.SeasonsPlayed);
            }

            //Calculate if there's a gap between 2 seasons played.
            foreach (String player in allPlayers.Keys)
            {
                String lastRound = "Fake";
                String lastSeason = "1z";
                DateTime lastPlayed = new(2012, 1, 1);
                //Skips players with 1 round played.
                if (allPlayers[player] > 1)
                {
                    //Goes through every seasons and compares gaps of players.
                    foreach (IronmanFDList stat in ironmanFDList)
                    {
                        String seasonRound = stat.Round;
                        String seasonNumber = stat.Season;
                        DateTime seasonDate = stat.Date;

                        if (stat.Stat == player)
                        {
                            if (lastPlayed != new DateTime(2012, 1, 1))
                            {
                                TimeSpan timeDiff = seasonDate - lastPlayed;
                                int gapDays = (int)timeDiff.TotalDays;
                                if (gapDays > 1095)
                                {
                                    String playerCompare = player;
                                    foreach (var playerGap in statGapList.ToList())
                                    {
                                        if (playerGap.DayGap == gapDays &&
                                            playerGap.StartRound == lastRound &&
                                            playerGap.StartSeason == lastSeason &&
                                            playerGap.EndRound == seasonRound &&
                                            playerGap.EndSeason == seasonNumber)
                                        {
                                            playerCompare = playerGap.Player + ", " + player;
                                            statGapList.Remove(playerGap);
                                        }
                                    }
                                    statGapList.Add(new StatsGaps(playerCompare, gapDays, lastRound, lastSeason, lastPlayed, seasonRound, seasonNumber, seasonDate));
                                }
                            }
                            lastRound = seasonRound;
                            lastSeason = seasonNumber;
                            lastPlayed = seasonDate;
                        }
                    }
                }
            }
        }
    }
}