namespace StatsAnalyzer
{
    public class EpisodeList(String episode, int timesUsed)
    {
        public String Episode { get; set; } = episode;
        public int TimesUsed { get; set; } = timesUsed;

        public static void UpdateEpisode(List<EpisodeList> episodeLists, String episode)
        {
            var episodeStats = episodeLists.Find(p => p.Episode == episode);
            episodeStats?.TimesUsed += 1;
        }
    }
}