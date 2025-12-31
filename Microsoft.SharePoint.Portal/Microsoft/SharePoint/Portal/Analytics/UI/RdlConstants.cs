using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Analytics.UI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class RdlConstants
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string AvgDailyRequestsPerMonth => GetString(LocStringId.Analytics_RdlAvgDailyRequestsPerMonth);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string AvgDailyUniqueUsersPerMonth => GetString(LocStringId.Analytics_RdlAvgDailyUniqueUsersPerMonth);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string AvgHitsPerDay => GetString(LocStringId.Analytics_RdlAvgHitsPerDay);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string ClickthroughDestination => GetString(LocStringId.Analytics_RdlClickthroughDestination);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Clickthroughs => GetString(LocStringId.Analytics_RdlClickthroughs);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Metric => GetString(LocStringId.Analytics_RdlMetric);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string NoReportData => GetString(LocStringId.Analytics_RdlNoReportData);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Page => GetString(LocStringId.Analytics_RdlPage);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string ReferringHost => GetString(LocStringId.Analytics_RdlReferringHost);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string ReferringPage => GetString(LocStringId.Analytics_RdlReferringPage);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Requests => GetString(LocStringId.Analytics_RdlRequests);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string SearchQuery => GetString(LocStringId.Analytics_RdlSearchQuery);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string SearchResultClickthroughs => GetString(LocStringId.Analytics_RdlSearchResultClickthroughs);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static StringCollection SummaryMeasureCaptions
	{
		get
		{
			StringCollection stringCollection = new StringCollection();
			stringCollection.Add(GetString(LocStringId.Analytics_Rdl30dAvgHitsPerDay));
			stringCollection.Add(GetString(LocStringId.Analytics_Rdl30dDistinctUsers));
			stringCollection.Add(GetString(LocStringId.Analytics_RdlDistinctUsersYesterday));
			stringCollection.Add(GetString(LocStringId.Analytics_RdlRequestsYesterday));
			stringCollection.Add(GetString(LocStringId.SearchAnalytics_RdlQueriesYesterday));
			stringCollection.Add(GetString(LocStringId.SearchAnalytics_RdlQueries30d));
			return stringCollection;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string UniqueUsers => GetString(LocStringId.Analytics_RdlUniqueUsers);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string User => GetString(LocStringId.Analytics_RdlUser);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Value => GetString(LocStringId.Analytics_RdlValue);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Web => GetString(LocStringId.Analytics_RdlWeb);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Query => GetString(LocStringId.SearchAnalytics_RdlQuery);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Scope => GetString(LocStringId.SearchAnalytics_RdlScope);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Occurrences => GetString(LocStringId.SearchAnalytics_RdlOccurrences);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Month => GetString(LocStringId.SearchAnalytics_RdlMonth);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Date => GetString(LocStringId.SearchAnalytics_RdlDate);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Queries => GetString(LocStringId.SearchAnalytics_RdlQueries);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string ClickthroughPercent => GetString(LocStringId.SearchAnalytics_RdlClickthroughPercent);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string BestBet => GetString(LocStringId.SearchAnalytics_RdlBestBet);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Clicks => GetString(LocStringId.SearchAnalytics_RdlClicks);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string PageAddress => GetString(LocStringId.SearchAnalytics_RdlPage);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Other => GetString(LocStringId.SearchAnalytics_RdlOther);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string Percent => GetString(LocStringId.SearchAnalytics_RdlPercent);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string SiteCollection => GetString(LocStringId.SearchAnalytics_RdlSiteCollection);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string CalendarFormat => (SPCalendarType)SPContext.Current.Web.RegionalSettings.CalendarType switch
	{
		SPCalendarType.Hebrew => "Hebrew", 
		SPCalendarType.Hijri => "Hijri", 
		SPCalendarType.Japan => "Japanese", 
		SPCalendarType.Korea => "Korea", 
		SPCalendarType.Taiwan => "Taiwan", 
		SPCalendarType.Thai => "Thai", 
		_ => "Gregorian", 
	};

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string LanguageFormat
	{
		get
		{
			int culture = checked((int)SPContext.Current.Web.RegionalSettings.LocaleId);
			return new CultureInfo(culture, useUserOverride: false).Name;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string TextDirectionFormat
	{
		get
		{
			if (!SPContext.Current.Web.RegionalSettings.IsUIRightToLeft)
			{
				return "LTR";
			}
			return "RTL";
		}
	}

	private static string GetString(LocStringId id)
	{
		return StringResourceManager.GetString(id);
	}
}
