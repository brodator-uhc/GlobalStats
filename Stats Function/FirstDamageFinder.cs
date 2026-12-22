using ClosedXML.Excel;

namespace StatsAnalyzer
{
    public class FirstDamageFinder
    {
        public static void GetFirstDamage(List<GlobalStats> globalStatsList, RedditPosts redditPosts, List<IronmanFDList> firstDamageList, 
            SeasonInfo seasonInfo, String seasonNumberPost, IXLRange firstDamageRange, IXLCell firstDamageTimeCell)
        {
            String firstDamagePost = "**S" + seasonNumberPost + ":** ";
            String firstDamageTime = "";
            foreach (IXLCell firstDamageCell in firstDamageRange.CellsUsed())
            {
                string firstDamage = firstDamageCell.GetString();
                if (seasonInfo.IsCrossoverSeason == false)
                {
                    if (!firstDamageTimeCell.GetString().Equals(""))
                    {
                        int hour = int.Parse(firstDamageTimeCell.GetString());
                        int minute = int.Parse(firstDamageTimeCell.CellRight().GetString());
                        int seconds = int.Parse(firstDamageTimeCell.CellRight(2).GetString());
                        DateTime time = new(DateTime.Today.Year, DateTime.Today.Month, DateTime.Today.Day, hour,minute,seconds);
                        firstDamageList.Add(new IronmanFDList(seasonInfo, firstDamage, time));
                    } else
                    {
                        DateTime time = new(DateTime.Today.Year, DateTime.Today.Month, DateTime.Today.Day, 0,0,0);
                        firstDamageList.Add(new IronmanFDList(seasonInfo, firstDamage, time));
                    }
                    GlobalStats.UpdateFirstDamages(globalStatsList, firstDamage);
                }
                firstDamagePost = firstDamagePost + firstDamage + ", ";
            }

            firstDamagePost = firstDamagePost.Remove(firstDamagePost.Length - 2);
            if (firstDamageTimeCell.GetString().Equals(""))
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("ERROR: First Damage time missing! " + seasonInfo.SeasonName + " " + seasonInfo.SeasonNumber);
            }
            else
            {
                firstDamageTime = " (" + firstDamageTimeCell.GetString() + ":" + firstDamageTimeCell.CellRight().GetString() + ":" + firstDamageTimeCell.CellRight(2).GetString() + ")";
            }
            redditPosts.FirstDamage.Add(firstDamagePost + firstDamageTime + Environment.NewLine);
        }
    }
}