using ClosedXML.Excel;

namespace StatsAnalyzer
{
    public class ScenarioFinder
    {
        public static void GetScenarios(List<GamemodesList> gamemodesList, List<TeamTypeList> teamTypeList, List<TeammatesList> teammatesList,
        List<VersionList> versionList, List<EpisodeList> episodeList, SeasonInfo seasonInfo)
        {
            if (seasonInfo.IsCrossoverSeason == false)
            {
                String[] gamemodeSplit = seasonInfo.SeasonGamemodes.Split(',');
                foreach (String scenario in gamemodeSplit)
                {
                    if (gamemodesList.Any(gm => gm.Gamemode == scenario))
                    {
                        GamemodesList.UpdateGamemodes(gamemodesList, scenario);
                    }
                    else
                    {
                        gamemodesList.Add(new GamemodesList(scenario, 1));
                    }
                }

                String[] teamTypeSplit = seasonInfo.SeasonTeamType.Split(',');
                foreach (String scenario in teamTypeSplit)
                {
                    if (teamTypeList.Any(gm => gm.TeamType == scenario))
                    {
                        TeamTypeList.UpdateTeamType(teamTypeList, scenario);
                    }
                    else
                    {
                        teamTypeList.Add(new TeamTypeList(scenario, 1));
                    }
                }

                String teammates = seasonInfo.SeasonTeammates;
                if (teammatesList.Any(gm => gm.Teammates == teammates))
                {
                    TeammatesList.UpdateTeammates(teammatesList, teammates);
                }
                else
                {
                    teammatesList.Add(new TeammatesList(teammates, 1));
                }

                String version = seasonInfo.SeasonVersion;
                if (versionList.Any(gm => gm.Version == version))
                {
                    VersionList.UpdateVersion(versionList, version);
                }
                else
                {
                    versionList.Add(new VersionList(version, 1));
                }

                String episode = seasonInfo.SeasonEpisodes;
                if (episodeList.Any(gm => gm.Episode == episode))
                {
                    EpisodeList.UpdateEpisode(episodeList, episode);
                }
                else
                {
                    episodeList.Add(new EpisodeList(episode, 1));
                }
            }
        }
    }
}