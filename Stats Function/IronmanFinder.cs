using ClosedXML.Excel;

namespace StatsAnalyzer
{
    public class IronmanFinder
    {
        public static void GetIronman(List<GlobalStats> globalStatsList, RedditPosts redditPosts, List<IronmanFDList> ironmanList,
            SeasonInfo seasonInfo, String seasonNumberPost, IXLRange ironmanRange, IXLCell ironmanTimeCell)
        {
            String ironmanPost = "**S" + seasonNumberPost + ":** ";
            String ironmanTime = "";
            foreach (IXLCell cell in ironmanRange.CellsUsed())
            {
                string value = cell.GetString();
                if (seasonInfo.IsCrossoverSeason == false)
                {
                    if (!ironmanTimeCell.GetString().Equals(""))
                    {
                        int hour = int.Parse(ironmanTimeCell.GetString());
                        int minute = int.Parse(ironmanTimeCell.CellRight().GetString());
                        int seconds = int.Parse(ironmanTimeCell.CellRight(2).GetString());
                        DateTime time = new(DateTime.Today.Year, DateTime.Today.Month, DateTime.Today.Day, hour,minute,seconds);
                        ironmanList.Add(new IronmanFDList(seasonInfo, value, time));
                    } else
                    {
                        DateTime time = new(DateTime.Today.Year, DateTime.Today.Month, DateTime.Today.Day, 0,0,0);
                        ironmanList.Add(new IronmanFDList(seasonInfo, value, time));
                    }
                    GlobalStats.UpdateIronmans(globalStatsList, value);
                }
                ironmanPost = ironmanPost + value + ", ";
            }
            ironmanPost = ironmanPost[..^2];
            if (ironmanTimeCell.GetString().Equals(""))
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("ERROR: Ironman time missing! " + seasonInfo.SeasonName + " " + seasonInfo.SeasonNumber);
            }
            else
            {
                ironmanTime = " (" + ironmanTimeCell.GetString() + ":" + ironmanTimeCell.CellRight().GetString() + ":" + ironmanTimeCell.CellRight(2).GetString() + ")";
            }
            redditPosts.Ironman.Add(ironmanPost + ironmanTime + Environment.NewLine);
        }
    }
}