using System;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCF;

internal class SimpleClientDTOFactory : ClientDTOFactory
{
	public SearchSettingDTO CreateSearchSettingDTO(SearchSetting ss)
	{
		if (ss == null)
		{
			return null;
		}
		SearchSettingDTO searchSettingDTO = null;
		if (ss is Synonym)
		{
			searchSettingDTO = new SynonymDTO((Synonym)ss);
		}
		if (ss is BestBet)
		{
			searchSettingDTO = new BestBetDTO((BestBet)ss);
		}
		if (ss is FeaturedContent)
		{
			searchSettingDTO = new FeaturedContentDTO((FeaturedContent)ss);
		}
		if (ss is Promotion)
		{
			searchSettingDTO = new PromotionDTO((Promotion)ss);
		}
		if (searchSettingDTO != null)
		{
			return searchSettingDTO;
		}
		throw new NotImplementedException();
	}

	public PromotedItemDTO CreatePromotedItemDTO(PromotedItem item)
	{
		if (item == null)
		{
			return null;
		}
		if (item is PromotedExpression)
		{
			return new PromotedExpressionDTO(item.Promotion.Id, null, null, item.Id, item.LastChanged, CreateSearchSettingGroupDTO(item.Promotion.Group.Id), ((PromotedExpression)item).Fql);
		}
		if (item is PromotedDocument)
		{
			return new PromotedDocumentDTO(item.Promotion.Id, null, null, item.Id, item.LastChanged, CreateSearchSettingGroupDTO(item.Promotion.Group.Id), ((PromotedDocument)item).DocumentId);
		}
		if (item is PromotedLocation)
		{
			return new PromotedLocationDTO(item.Promotion.Id, null, null, item.Id, item.LastChanged, CreateSearchSettingGroupDTO(item.Promotion.Group.Id), ((PromotedLocation)item).Uri.ToString());
		}
		throw new NotSupportedException();
	}

	public KeywordDTO CreateKeywordDTO(Keyword current)
	{
		return new KeywordDTO(current);
	}

	public KeywordDTO CreateKeywordDTO(string name, string description, SearchSettingGroupDTO group)
	{
		return new KeywordDTO(name, description, -1L, DateTime.Now, group);
	}

	public BestBetDTO CreateBestBetDTO(long id, string name, string description, string teaser, string type, Uri uri, short? position, SearchSettingGroupDTO group, DateTime? start, DateTime? end)
	{
		return new BestBetDTO(id, name, description, -1L, teaser, type, uri, position, DateTime.Now, group, start, end);
	}

	public SearchSettingGroupDTO CreateSearchSettingGroupDTO(SearchSettingGroup group)
	{
		return new SearchSettingGroupDTO(group.Name, group.Description, group.Id, group.LastChanged);
	}

	public SearchSettingGroupDTO CreateSearchSettingGroupDTO(string name, string desc, long id, DateTime lastChanged)
	{
		return new SearchSettingGroupDTO(name, desc, id, lastChanged);
	}

	public SearchSettingGroupDTO CreateSearchSettingGroupDTO(long id)
	{
		return CreateSearchSettingGroupDTO(null, null, id, DateTime.Now);
	}

	public FeaturedContentDTO CreateFeaturedContentDTO(long id, string name, string description, string teaser, string type, Uri uri, short? position, SearchSettingGroupDTO group, DateTime? start, DateTime? end)
	{
		return new FeaturedContentDTO(id, name, description, -1L, teaser, type, uri, position, DateTime.Now, group, start, end);
	}

	public PromotionDTO CreatePromotionDTO(long id, string name, string description, int value, SearchSettingGroupDTO group, DateTime? start, DateTime? end)
	{
		return new PromotionDTO(id, name, description, -1L, value, group, start, end, DateTime.Now);
	}

	public SynonymDTO CreateSynonymDTO(long id, string synonym, string term, string desc, SearchSettingGroupDTO dto, long? contextId, DateTime? start, DateTime? end, SynonymExpansionType type)
	{
		return new SynonymDTO(id, synonym, term, desc, -1L, DateTime.Now, dto, contextId, start, end, type);
	}

	public ContextDTO CreateContextDTO(string name, string description, SearchSettingGroupDTO dto)
	{
		return new ContextDTO(name, description, -1L, DateTime.Now, dto, null);
	}
}
