using System;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the day or days of the month for the crawl schedule.</summary>
[Flags]
public enum DaysOfMonth
{
	/// <summary>Specifies the first day of the month for the crawl schedule.</summary>
	Day1 = 1,
	/// <summary>Specifies the second day of the month for the crawl schedule.</summary>
	Day2 = 2,
	/// <summary>Specifies the third day of the month for the crawl schedule.</summary>
	Day3 = 4,
	/// <summary>Specifies the fourth day of the month for the crawl schedule.</summary>
	Day4 = 8,
	/// <summary>Specifies the fifth day of the month for the crawl schedule.</summary>
	Day5 = 0x10,
	/// <summary>Specifies the sixth day of the month for the crawl schedule.</summary>
	Day6 = 0x20,
	/// <summary>Specifies the seventh day of the month for the crawl schedule.</summary>
	Day7 = 0x40,
	/// <summary>Specifies the eighth day of the month for the crawl schedule.</summary>
	Day8 = 0x80,
	/// <summary>Specifies the ninth day of the month for the crawl schedule.</summary>
	Day9 = 0x100,
	/// <summary>Specifies the tenth day of the month for the crawl schedule.</summary>
	Day10 = 0x200,
	/// <summary>Specifies the eleventh day of the month for the crawl schedule.</summary>
	Day11 = 0x400,
	/// <summary>Specifies the twelfth day of the month for the crawl schedule.</summary>
	Day12 = 0x800,
	/// <summary>Specifies the thirteenth day of the month for the crawl schedule.</summary>
	Day13 = 0x1000,
	/// <summary>Specifies the fourteenth day of the month for the crawl schedule.</summary>
	Day14 = 0x2000,
	/// <summary>Specifies the fifteenth day of the month for the crawl schedule.</summary>
	Day15 = 0x4000,
	/// <summary>Specifies the sixteenth day of the month for the crawl schedule.</summary>
	Day16 = 0x8000,
	/// <summary>Specifies the seventeenth day of the month for the crawl schedule.</summary>
	Day17 = 0x10000,
	/// <summary>Specifies the eighteenth day of the month for the crawl schedule.</summary>
	Day18 = 0x20000,
	/// <summary>Specifies the nineteenth day of the month for the crawl schedule.</summary>
	Day19 = 0x40000,
	/// <summary>Specifies the twentieth of the month for the crawl schedule.</summary>
	Day20 = 0x80000,
	/// <summary>Specifies the twenty-first day of the month for the crawl schedule.</summary>
	Day21 = 0x100000,
	/// <summary>Specifies the twenty-second day of the month for the crawl schedule.</summary>
	Day22 = 0x200000,
	/// <summary>Specifies the twenty-third day of the month for the crawl schedule.</summary>
	Day23 = 0x400000,
	/// <summary>Specifies the twenty-fourth day of the month for the crawl schedule.</summary>
	Day24 = 0x800000,
	/// <summary>Specifies the twenty-fifth day of the month for the crawl schedule.</summary>
	Day25 = 0x1000000,
	/// <summary>Specifies the twenty-sixth day of the month for the crawl schedule.</summary>
	Day26 = 0x2000000,
	/// <summary>Specifies the twenty-seventh day of the month for the crawl schedule.</summary>
	Day27 = 0x4000000,
	/// <summary>Specifies the twenty-eighth day of the month for the crawl schedule.</summary>
	Day28 = 0x8000000,
	/// <summary>Specifies the twenty-ninth day of the month for the crawl schedule.</summary>
	Day29 = 0x10000000,
	/// <summary>Specifies the thirtieth day of the month for the crawl schedule.</summary>
	Day30 = 0x20000000,
	/// <summary>Specifies the thirty-first day of the month for the crawl schedule.</summary>
	Day31 = 0x40000000,
	/// <summary>Specifies all days of the month for the crawl schedule.</summary>
	Everyday = int.MaxValue
}
