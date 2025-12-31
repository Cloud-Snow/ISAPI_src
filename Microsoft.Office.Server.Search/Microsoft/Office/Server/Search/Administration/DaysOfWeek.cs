using System;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the day or days of the week for the crawl schedule.</summary>
[Flags]
public enum DaysOfWeek
{
	/// <summary>Specifies Sunday as the week day for the crawl schedule.</summary>
	Sunday = 1,
	/// <summary>Specifies Monday as the day of the week for the crawl schedule.</summary>
	Monday = 2,
	/// <summary>Specifies Tuesday as the day of the week for the crawl schedule.</summary>
	Tuesday = 4,
	/// <summary>Specifies Wednesday as the day of the week for the crawl schedule.</summary>
	Wednesday = 8,
	/// <summary>Specifies Thursday as the day of the week for the crawl schedule.</summary>
	Thursday = 0x10,
	/// <summary>Specifies Friday as the day of the week for the crawl schedule.</summary>
	Friday = 0x20,
	/// <summary>Specifies Saturday as the day of the week for the crawl schedule.</summary>
	Saturday = 0x40,
	/// <summary>Specifies all weekdays for the crawl schedule.</summary>
	Everyday = 0x7F,
	/// <summary>Specifies Monday, Tuesday, Wednesday, Thursday, and Friday as the days of the week for the crawl schedule.</summary>
	Weekdays = 0x3E,
	/// <summary>Specifies Saturday and Sunday as the days of the week for the crawl schedule.</summary>
	Weekends = 0x41
}
