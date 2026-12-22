namespace StatsAnalyzer
{
    public class VersionList(String version, int timesUsed)
    {
        public String Version { get; set; } = version;
        public int TimesUsed { get; set; } = timesUsed;

        public static void UpdateVersion(List<VersionList> versionLists, String version)
        {
            var versionStats = versionLists.Find(p => p.Version == version);
            versionStats?.TimesUsed += 1;
        }
    }
}