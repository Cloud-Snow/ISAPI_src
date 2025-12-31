using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class WCFAwareRichDomainObjectFactory : WCFAwareDomainObjectFactory
{
	public override SynonymCollection CreateSynonymCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		if (settings == null)
		{
			return null;
		}
		return new SynonymCollectionImplRichWCF(keyword, settings, serviceLocator);
	}

	public override BestBetCollection CreateBestBetCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		if (settings == null)
		{
			return null;
		}
		return new BestBetCollectionImplRichWCF(keyword, settings, serviceLocator, filter);
	}

	public override PromotionCollection CreatePromotionCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		if (settings == null)
		{
			return null;
		}
		return new PromotionCollectionImplRichWCF(keyword, settings, serviceLocator, filter);
	}

	public override FeaturedContentCollection CreateFeaturedContentCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		if (settings == null)
		{
			return null;
		}
		return new FeaturedContentCollectionImplRichWCF(keyword, settings, serviceLocator, filter);
	}

	public override PromotedItemCollection CreatePromotedItemCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, IEnumerable<PromotedItemDTO> items, Promotion promotion)
	{
		if (items == null)
		{
			return null;
		}
		return new PromotedItemCollectionImplRichWCF(items, serviceLocator, promotion);
	}

	public override Promotion CreatePromotion(PromotionDTO dto, ServiceLocator<KeywordService> context, Keyword keyword)
	{
		if (dto == null)
		{
			return null;
		}
		return new PromotionImplRichWCF(context, keyword, dto);
	}

	public override Keyword CreateKeyword(ServiceLocator<KeywordService> context, KeywordDTO dto)
	{
		if (dto == null)
		{
			return null;
		}
		return new KeywordImplRichWCF(context, dto);
	}
}
