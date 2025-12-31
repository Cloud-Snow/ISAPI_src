using System;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the month or months of the year for the crawl schedule.</summary>
[Flags]
public enum MonthsOfYear
{
	/// <summary>Specifies January as the month for the crawl schedule.</summary>
	January = 1,
	/// <summary>Specifies February as the month for the crawl schedule.</summary>
	February = 2,
	/// <summary>Specifies March as the month for the crawl schedule.</summary>
	March = 4,
	/// <summary>Specifies April as the month for the crawl schedule.</summary>
	April = 8,
	/// <summary>Specifies May as the month for the crawl schedule.</summary>
	May = 0x10,
	/// <summary>Specifies June as the month for the crawl schedule.</summary>
	June = 0x20,
	/// <summary>Specifies July as the month for the crawl schedule.</summary>
	July = 0x40,
	/// <summary>Specifies August as the month for the crawl schedule.</summary>
	August = 0x80,
	/// <summary>Specifies September as the month for the crawl schedule.</summary>
	September = 0x100,
	/// <summary>Specifies October as the month for the crawl schedule.</summary>
	October = 0x200,
	/// <summary>Specifies November as the month for the crawl schedule.</summary>
	November = 0x400,
	/// <summary>Specifies December as the month for the crawl schedule.</summary>
	December = 0x800,
	/// <summary>Specifies all months for the crawl schedule.</summary>
	AllMonths = 0xFFF
}
