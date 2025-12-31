using System;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal static class KeywordItemTypeToCodeMapper
{
	public static KeywordItemType ItemTypeOf(Type type)
	{
		if (type == typeof(BestBet) || type == typeof(BestBetDTO))
		{
			return KeywordItemType.BestBet;
		}
		if (type == typeof(FeaturedContent) || type == typeof(FeaturedContentDTO))
		{
			return KeywordItemType.FeaturedContent;
		}
		if (type == typeof(Synonym) || type == typeof(SynonymDTO))
		{
			return KeywordItemType.Synonym;
		}
		if (type == typeof(Promotion) || type == typeof(PromotionDTO))
		{
			return KeywordItemType.Promotion;
		}
		if (type == typeof(SearchSetting) || type == typeof(SearchSettingDTO))
		{
			return KeywordItemType.SearchSetting;
		}
		throw new NotSupportedException("Unsupported type: " + type);
	}
}
