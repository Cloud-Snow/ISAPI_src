using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface SearchSettingGroup : IComparable<SearchSettingGroup>, Describable, Identifiable
{
	ContextCollection Contexts { get; }

	KeywordCollection Keywords { get; }

	ICollection<Promotion> Promotions { get; }

	ICollection<Promotion> PromotionsWithKeyword { get; }

	PromotionCollection PromotionsWithoutKeyword { get; }

	ICollection<BestBet> BestBets { get; }

	ICollection<BestBet> BestBetsWithKeyword { get; }

	BestBetCollection BestBetsWithoutKeyword { get; }

	ICollection<FeaturedContent> FeaturedContent { get; }

	ICollection<FeaturedContent> FeaturedContentWithKeyword { get; }

	FeaturedContentCollection FeaturedContentWithoutKeyword { get; }

	ContextCollection GetContexts(string filter);

	KeywordCollection GetKeywords(string filter);

	ICollection<Promotion> GetPromotions(string filter);

	ICollection<Promotion> GetPromotionsWithKeyword(string filter);

	PromotionCollection GetPromotionsWithoutKeyword(string filter);

	ICollection<BestBet> GetBestBets(string filter);

	ICollection<BestBet> GetBestBetsWithKeyword(string filter);

	BestBetCollection GetBestBetsWithoutKeyword(string filter);

	ICollection<FeaturedContent> GetFeaturedContent(string filter);

	ICollection<FeaturedContent> GetFeaturedContentWithKeyword(string filter);

	FeaturedContentCollection GetFeaturedContentWithoutKeyword(string filter);
}
