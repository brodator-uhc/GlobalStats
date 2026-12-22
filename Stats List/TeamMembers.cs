namespace StatsAnalyzer
{
    public class TeammatesList(String teammates, int timesUsed)
    {
        public String Teammates { get; set; } = teammates;
        public int TimesUsed { get; set; } = timesUsed;

        public static void UpdateTeammates(List<TeammatesList> teammatesLists, String teammates)
        {
            var teammatesStats = teammatesLists.Find(p => p.Teammates == teammates);
            teammatesStats?.TimesUsed += 1;
        }
    }
}