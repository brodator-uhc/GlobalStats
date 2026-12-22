namespace StatsAnalyzer
{
    public class IronmanFDList(SeasonInfo seasonInfo, String stat, DateTime time)
    {
        public String Round { get; set; } = seasonInfo.SeasonName;
        public String Season { get; set; } = seasonInfo.SeasonNumber;
        public DateTime Date { get; set; } = seasonInfo.SeasonDate;
        public String Stat { get; set; } = stat;
        public DateTime Time { get; set; } = time;
    }
}