using System;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCF;

internal interface ClientDTOFactory
{
	SearchSettingDTO CreateSearchSettingDTO(SearchSetting ss);

	PromotedItemDTO CreatePromotedItemDTO(PromotedItem item);

	KeywordDTO CreateKeywordDTO(Keyword current);

	KeywordDTO CreateKeywordDTO(string name, string description, SearchSettingGroupDTO group);

	BestBetDTO CreateBestBetDTO(long id, string name, string description, string teaser, string type, Uri uri, short? position, SearchSettingGroupDTO dto, DateTime? start, DateTime? end);

	SearchSettingGroupDTO CreateSearchSettingGroupDTO(long id);

	FeaturedContentDTO CreateFeaturedContentDTO(long id, string name, string description, string teaser, string type, Uri uri, short? position, SearchSettingGroupDTO dto, DateTime? start, DateTime? end);

	PromotionDTO CreatePromotionDTO(long id, string name, string description, int value, SearchSettingGroupDTO dto, DateTime? start, DateTime? end);

	SynonymDTO CreateSynonymDTO(long id, string synonym, string term, string desc, SearchSettingGroupDTO dto, long? contextId, DateTime? start, DateTime? end, SynonymExpansionType type);

	ContextDTO CreateContextDTO(string name, string description, SearchSettingGroupDTO dto);

	SearchSettingGroupDTO CreateSearchSettingGroupDTO(SearchSettingGroup group);
}
