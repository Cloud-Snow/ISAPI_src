using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal interface DomainObjectFactory
{
	ContextExpression CreateContextExpression(ContextExpressionDTO dto, Context context, ServiceLocator<KeywordService> serviceLocator);

	SearchSetting CreateSearchSetting(SearchSettingDTO dto, ServiceLocator<KeywordService> serviceLocator, Keyword keyword);

	PromotedItem CreatePromotedItem(PromotedItemDTO dto, ServiceLocator<KeywordService> serviceLocator, Promotion promotion);

	SearchSetting CreateSearchSetting(SearchSettingDTO dto, ServiceLocator<KeywordService> serviceLocator, SearchSettingGroup group);

	Context CreateContext(ContextDTO added, ServiceLocator<KeywordService> serviceLocator, SearchSettingGroup group);

	BestBetCollection CreateBestBetCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter);

	SynonymCollection CreateSynonymCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator);

	PromotionCollection CreatePromotionCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter);

	FeaturedContentCollection CreateFeaturedContentCollection(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter);

	ContextCollection CreateContextCollection(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter, SearchSetting ss);

	Keyword CreateKeyword(ServiceLocator<KeywordService> serviceLocator, KeywordDTO dto);

	SearchSettingGroup CreateSearchSettingGroup(ServiceLocator<KeywordService> serviceLocator, SearchSettingGroupDTO group);

	SynonymCollection CreateSynonymCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter);

	BestBetCollection CreateBestBetCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter);

	PromotionCollection CreatePromotionCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter);

	FeaturedContentCollection CreateFeaturedContentCollection(Keyword keyword, IEnumerable<SearchSettingDTO> settings, ServiceLocator<KeywordService> serviceLocator, string filter);

	PromotedItemCollection CreatePromotedItemCollection(Keyword keyword, ServiceLocator<KeywordService> cx, IEnumerable<PromotedItemDTO> promotions, Promotion promotion);

	PromotedItemCollection CreatePromotedItemCollection(ServiceLocator<KeywordService> serviceLocator, Promotion promotion);

	KeywordCollection CreateKeywordCollection(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter);

	ICollection<T> CreateSearchSettingWithKeywordCollection<T>(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter, bool global, Context cx) where T : SearchSetting;

	ICollection<T> CreateSearchSettingWithKeywordCollection<T>(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, string filter, bool global) where T : SearchSetting;
}
