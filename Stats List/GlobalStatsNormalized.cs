namespace StatsAnalyzer
{
    public class GlobalStatsNormalized(String player, Double seasonsPlayed, Double wins, Double alives, Double runnerUps, Double kills, 
    Double topFrags, Double pveDeaths, Double firstBloods, Double firstDeaths, Double ironmans, Double firstDamages, Double deaths, 
    Double totalUniques, Double kdr, Double kpr)
    {
        public String Player { get; set; } = player;
        public Double SeasonsPlayed { get; set; } = seasonsPlayed;
        public Double Wins { get; set; } = wins;
        public Double Alives { get; set; } = alives;
        public Double RunnerUps { get; set; } = runnerUps;
        public Double Kills { get; set; } = kills;
        public Double TopFrags { get; set; } = topFrags;
        public Double PveDeaths { get; set; } = pveDeaths;
        public Double FirstBloods { get; set; } = firstBloods;
        public Double FirstDeaths { get; set; } = firstDeaths;
        public Double Ironmans { get; set; } = ironmans;
        public Double FirstDamages { get; set; } = firstDamages;
        public Double Deaths { get; set; } = deaths;
        public Double TotalUniques { get; set; } = totalUniques;
        public Double KDR { get; set; } = kdr;
        public Double KPR { get; set; } = kpr;
    }
}