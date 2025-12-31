using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class WCFAwareDomainObjectFactory : DomainObjectFactory
{
	public ContextExpression CreateContextExpression(ContextExpressionDTO dto, Context context, ServiceLocator<KeywordService> serviceLocator)
	{
		if (dto == null)
		{
			return null;
		}
		AggregateContextExpression parent = (AggregateContextExpression)((dto.Parent == null) ? null : CreateContextExpression(dto.Parent, context, serviceLocator));
		return dto.ExpressionType switch
		{
			ExpressionTypes.AND => new AggregateExpressionAndImplWCF(context, serviceLocator, dto.Id, parent), 
			ExpressionTypes.OR => new AggregateExpressionOrImplWCF(context, serviceLocator, dto.Id, parent), 
			ExpressionTypes.NOT => new AggregateExpressionNotImplWCF(context, serviceLocator, dto.Id, parent), 
			ExpressionTypes.MATCH => new KeyValueContextExpressionMatchImplWCF(context, serviceLocator, dto.Id, dto.Name, dto.Value, parent), 
			_ => throw new NotImplementedException(), 
		};
	}

	public PromotedItem CreatePromotedItem(PromotedItemDTO dto, ServiceLocator<KeywordService> serviceLocator, Promotion promotion)
	{
		if (dto == null)
		{
			return null;
		}
		if (dto is PromotedExpressionDTO)
		{
			return new PromotedExpressionImplWCF(serviceLocator, promotion, dto);
		}
		if (dto is PromotedDocumentDTO)
		{
			return new PromotedDocumentImplWCF(serviceLocator, promotion, dto);
		}
		if (dto is PromotedLocationDTO)
		{
			return new PromotedLocationImplWCF(serviceLocator, promotion, dto);
		}
		throw new NotImplementedException();
	}

	public SearchSetting CreateSearchSetting(SearchSettingDTO dto, ServiceLocator<KeywordService> serviceLocator, SearchSettingGroup group)
	{
		if (dto == null)
		{
			return null;
		}
		if (dto.keyword != null)
		{
			Keyword keyword = CreateKeyword(serviceLocator, dto.keyword);
			return CreateSearchSetting(dto, serviceLocator, keyword);
		}
		throw new ArgumentNullException();
	}

	protected virtual Synonym CreateSynonym(SynonymDTO dto, ServiceLocator<KeywordService> serviceLocator, Keyword k)
	{
		return new SynonymImplWCF(serviceLocator, k, dto);
	}

	public Context CreateContext(ContextDTO dto, ServiceLocator<KeywordService> serviceLocator, SearchSettingGroup group)
	{
		if (dto == null)
		{
			return null;
		}
		return new ContextImplWCF(group, serviceLocator, dto);
	}

	public BestBetCollection CreateBestBetCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		return new BestBetCollectionImplWCF(keyword, serviceLocator, filter);
	}

	public SynonymCollection CreateSynonymCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator)
	{
		return new SynonymCollectionImplWCF(keyword, serviceLocator);
	}

	public PromotionCollection CreatePromotionCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		return new PromotionCollectionImplWCF(keyword, serviceLocator, filter);
	}

	public FeaturedContentCollection CreateFeaturedContentCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		return new FeaturedContentCollectionImplWCF(keyword, serviceLocator, filter);
	}

	public ContextCollection CreateContextCollection(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter, SearchSetting ss)
	{
		return new ContextCollectionImplWCF(group, serviceLocator, filter, ss);
	}

	public virtual Keyword CreateKeyword(ServiceLocator<KeywordService> serviceLocator, KeywordDTO dto)
	{
		if (dto == null)
		{
			return null;
		}
		return new KeywordImplWCF(serviceLocator, dto);
	}

	public SearchSettingGroup CreateSearchSettingGroup(ServiceLocator<KeywordService> serviceLocator, SearchSettingGroupDTO dto)
	{
		if (dto == null)
		{
			return null;
		}
		return new SearchSettingGroupImplWCF(serviceLocator, dto);
	}

	public virtual SynonymCollection CreateSynonymCollection(Keyword keyword, IList<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		throw new NotImplementedException();
	}

	public SearchSetting CreateSearchSetting(SearchSettingDTO dto, ServiceLocator<KeywordService> serviceLocator, Keyword keyword)
	{
		if (dto == null)
		{
			return null;
		}
		if (dto is SynonymDTO)
		{
			return CreateSynonym((SynonymDTO)dto, serviceLocator, keyword);
		}
		if (dto is BestBetDTO)
		{
			return CreateBestBet((BestBetDTO)dto, serviceLocator, keyword);
		}
		if (dto is PromotionDTO)
		{
			return CreatePromotion((PromotionDTO)dto, serviceLocator, keyword);
		}
		if (dto is FeaturedContentDTO)
		{
			return CreateFeaturedContent((FeaturedContentDTO)dto, serviceLocator, keyword);
		}
		throw new NotImplementedException();
	}

	public virtual FeaturedContent CreateFeaturedContent(FeaturedContentDTO dto, ServiceLocator<KeywordService> serviceLocator, Keyword keyword)
	{
		return new FeaturedContentImplWCF(serviceLocator, keyword, dto);
	}

	public virtual BestBet CreateBestBet(BestBetDTO dto, ServiceLocator<KeywordService> serviceLocator, Keyword keyword)
	{
		return new BestBetImplWCF(serviceLocator, keyword, dto);
	}

	public virtual Promotion CreatePromotion(PromotionDTO dto, ServiceLocator<KeywordService> serviceLocator, Keyword keyword)
	{
		return new PromotionImplWCF(serviceLocator, keyword, dto);
	}

	public static string TypeToText(ExpressionTypes type)
	{
		return type switch
		{
			ExpressionTypes.AND => "AND", 
			ExpressionTypes.OR => "OR", 
			ExpressionTypes.NOT => "NOT", 
			ExpressionTypes.MATCH => "MATCH", 
			_ => "UNKNOWN", 
		};
	}

	public virtual BestBetCollection CreateBestBetCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		throw new NotImplementedException();
	}

	public virtual PromotionCollection CreatePromotionCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		throw new NotImplementedException();
	}

	public virtual FeaturedContentCollection CreateFeaturedContentCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		throw new NotImplementedException();
	}

	public virtual PromotedItemCollection CreatePromotedItemCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, IEnumerable<PromotedItemDTO> items, Promotion promotion)
	{
		throw new NotImplementedException();
	}

	public PromotedItemCollection CreatePromotedItemCollection(ServiceLocator<KeywordService> serviceLocator, Promotion promotion)
	{
		return new PromotedItemCollectionImplWCF(serviceLocator, promotion);
	}

	public KeywordCollection CreateKeywordCollection(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		return new KeywordCollectionImplWCF(group, serviceLocator, filter);
	}

	public ICollection<T> CreateSearchSettingWithKeywordCollection<T>(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter, bool global, Context cx) where T : SearchSetting
	{
		return new SearchSettingWithKeywordCollectionWCF<T>(group, serviceLocator, filter, global, cx);
	}

	public ICollection<T> CreateSearchSettingWithKeywordCollection<T>(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter, bool global) where T : SearchSetting
	{
		return CreateSearchSettingWithKeywordCollection<T>(group, serviceLocator, filter, global, null);
	}

	public virtual SynonymCollection CreateSynonymCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter)
	{
		throw new NotImplementedException();
	}
}
