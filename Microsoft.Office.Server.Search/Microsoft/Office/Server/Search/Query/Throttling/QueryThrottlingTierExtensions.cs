using System.Globalization;

namespace Microsoft.Office.Server.Search.Query.Throttling;

public static class QueryThrottlingTierExtensions
{
	public static string ToLocalizedString(this QueryThrottlingTier tier, CultureInfo cultureInfo)
	{
		return tier switch
		{
			QueryThrottlingTier.Top => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.QueryThrottling_Tier_Label_Top, cultureInfo), 
			QueryThrottlingTier.Middle => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.QueryThrottling_Tier_Label_Middle, cultureInfo), 
			QueryThrottlingTier.Bottom => Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.QueryThrottling_Tier_Label_Bottom, cultureInfo), 
			_ => tier.ToString(), 
		};
	}
}
