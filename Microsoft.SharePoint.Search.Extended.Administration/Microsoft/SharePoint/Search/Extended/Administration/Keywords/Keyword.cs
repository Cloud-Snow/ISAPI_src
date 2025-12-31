using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface Keyword : IComparable<Keyword>, Identifiable
{
	string Term { get; set; }

	string Definition { get; set; }

	SynonymCollection Synonyms { get; }

	BestBetCollection BestBets { get; }

	PromotionCollection Promotions { get; }

	FeaturedContentCollection FeaturedContent { get; }

	SearchSettingGroup Group { get; }

	Synonym AddSynonym(string synonymTerm);

	bool RemoveSynonym(string synonymTerm);

	Synonym AddSynonym(string synonymTerm, SynonymExpansionType type);

	BestBet AddBestBet(string bestBetName);

	bool RemoveBestBet(string bestBetName);

	BestBet AddBestBet(string bestBetName, Uri uri);

	BestBet AddBestBet(string bestBetName, string htmlTeaser, Uri uri);

	Promotion AddPromotion(string promotionName);

	bool RemovePromotion(string promotionName);

	FeaturedContent AddFeaturedContent(string featuredContentName);

	bool RemoveFeaturedContent(string featuredContentName);
}
