using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class KeywordImplRichWCF : KeywordImplWCF
{
	private readonly SynonymCollection synonyms;

	private readonly BestBetCollection bestBets;

	private readonly FeaturedContentCollection featuredContent;

	private readonly PromotionCollection promotions;

	public override SynonymCollection Synonyms => synonyms;

	public override BestBetCollection BestBets => bestBets;

	public override FeaturedContentCollection FeaturedContent => featuredContent;

	public override PromotionCollection Promotions => promotions;

	public KeywordImplRichWCF(ServiceLocator<KeywordService> serviceLocator, KeywordDTO dto)
		: base(serviceLocator, dto)
	{
		synonyms = domainObjectFactory.CreateSynonymCollection(this, dto.SearchSettings, serviceLocator, null);
		bestBets = domainObjectFactory.CreateBestBetCollection(this, dto.SearchSettings, serviceLocator, null);
		promotions = domainObjectFactory.CreatePromotionCollection(this, dto.SearchSettings, serviceLocator, null);
		featuredContent = domainObjectFactory.CreateFeaturedContentCollection(this, dto.SearchSettings, serviceLocator, null);
	}

	public override bool RemoveSynonym(string synonymTerm)
	{
		return Synonyms.RemoveSynonym(synonymTerm);
	}

	public override bool RemoveBestBet(string bestBetName)
	{
		return BestBets.RemoveBestBet(bestBetName);
	}

	public override BestBet AddBestBet(string bestBetName, string htmlTeaser, Uri uri)
	{
		return BestBets.AddBestBet(bestBetName, null, htmlTeaser, "text/html", uri, 0, null, null, null);
	}

	public override Promotion AddPromotion(string promotionName)
	{
		return Promotions.AddPromotion(promotionName);
	}

	public override bool RemovePromotion(string promotionName)
	{
		return Promotions.RemovePromotion(promotionName);
	}

	public override FeaturedContent AddFeaturedContent(string featuredContentName)
	{
		return FeaturedContent.AddFeaturedContent(featuredContentName);
	}

	public override bool RemoveFeaturedContent(string featuredContentName)
	{
		return FeaturedContent.RemoveFeaturedContent(featuredContentName);
	}
}
