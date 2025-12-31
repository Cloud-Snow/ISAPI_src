using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies the date and time format.</summary>
[ClientCallableType(Name = "DateTimeFormat")]
[SubsetCallableType]
public enum SPDateFormat
{
	/// <summary>Specifies that both date and time are included.</summary>
	DateTime,
	/// <summary>Specifies that only the date is included.</summary>
	DateOnly,
	/// <summary>Specifies that only time is included.</summary>
	TimeOnly,
	/// <summary>ISO8601 time format YYYY-MM-DDTHH:MM:SSZ.</summary>
	ISO8601,
	/// <summary>Specifies that only the month and day are included.</summary>
	MonthDayOnly,
	MonthYearOnly,
	LongDate,
	UnknownFormat
}
