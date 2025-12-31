namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies the time interval on which a usage report for a Web site is based.</summary>
public enum SPUsagePeriodType
{
	/// <summary>Returns usage information for each day during the past 31 days starting from the previous day. </summary>
	day,
	/// <summary>Summarizes usage information for the last 31 days relative to the previous day.</summary>
	lastMonth
}
