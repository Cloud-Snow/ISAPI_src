using System;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the week or weeks of the month for the crawl schedule.</summary>
[Flags]
public enum WeeksOfMonth
{
	/// <summary>Specifies the first week of the month for the crawl schedule.</summary>
	First = 1,
	/// <summary>Specifies the second week of the month for the crawl schedule.</summary>
	Second = 2,
	/// <summary>Specifies the third week of the month for the crawl schedule.</summary>
	Third = 4,
	/// <summary>Specifies the fourth week of the month for the crawl schedule.</summary>
	Fourth = 8,
	/// <summary>Specifies the last week of the month for the crawl schedule.</summary>
	Last = 0x10,
	/// <summary>Specifies all weeks of the month for the crawl schedule.</summary>
	AllWeeks = 0x1F
}
