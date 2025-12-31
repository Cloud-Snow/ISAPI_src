using System;
using System.Collections.Generic;
using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
[ServiceKnownType(typeof(BestBetDTO))]
[ServiceKnownType(typeof(ContextDTO))]
[ServiceKnownType(typeof(ContextExpressionDTO))]
[ServiceKnownType(typeof(FeaturedContentDTO))]
[ServiceKnownType(typeof(KeywordDTO))]
[ServiceKnownType(typeof(ManagedResultDTO))]
[ServiceKnownType(typeof(PromotedDocumentDTO))]
[ServiceKnownType(typeof(PromotedExpressionDTO))]
[ServiceKnownType(typeof(PromotedItemDTO))]
[ServiceKnownType(typeof(PromotedLocationDTO))]
[ServiceKnownType(typeof(PromotionDTO))]
[ServiceKnownType(typeof(SearchSettingDTO))]
[ServiceKnownType(typeof(SearchSettingGroupDTO))]
[ServiceKnownType(typeof(SynonymDTO))]
internal interface KeywordService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool RemovePromotedItem(long itemId, long promotionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountPromotedItems(long promitionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemovePromotedItems(long promotionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsPromotedItem(long itemId, long promotionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	PromotedItemDTO AddPromotedItem(PromotedItemDTO promotedItem);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	PromotedItemDTO UpdatePromotedItem(PromotedItemDTO promotedItem);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<PromotionDTO> GetPromotionPagedResult(long keywordId, PromotionSortField field, SortDirection direction, int offset, int count, string filter);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<PromotedItemDTO> GetPromotedItems(long promotionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<PromotedDocumentDTO> GetPromotedDocuments(long promotionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<PromotedExpressionDTO> GetPromotedExpressions(long promotionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<PromotedLocationDTO> GetPromotedLocations(long promotionId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<BestBetDTO> GetBestBetPagedResult(long keywordId, BestBetSortField field, SortDirection direction, int offset, int count, string filter);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<FeaturedContentDTO> GetFeaturedContentPagedResult(long keywordId, FeaturedContentSortField field, SortDirection direction, int offset, int count, string filter);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	SynonymDTO AddSynonym(SynonymDTO synonym);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountSearchSettingsByCriteria(long keywordId, KeywordItemType type, string filter);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsSearchSettingByCriteria(string searchSettingName, long keywordId, KeywordItemType type);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsSearchSettingById(long searchSettingId, long? contextId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveSearchSettingsByCriteria(long keywordId, KeywordItemType type, string filter);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool RemoveSearchSetting(long searchSettingId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	DateTime? RemoveNamedSearchSettingByType(string searchSettingName, long keywordId, KeywordItemType type);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	SearchSettingDTO AddSearchSetting(SearchSettingDTO searchSetting, long? contextId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	SearchSettingDTO GetSearchSettingByNameAndType(string searchSettingName, long keywordId, KeywordItemType type);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountSearchSettingsForGroupByCriteria(long groupId, KeywordItemType type, string filter, bool global);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<SynonymDTO> GetSynonymPagedResult(long keywordId, SynonymSortField field, SortDirection direction, int offset, int count, string filter);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	SearchSettingDTO UpdateSearchSetting(SearchSettingDTO searchSetting);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<SearchSettingDTO> GetSearchSettingPagedResult(long groupId, SearchSettingSortField field, SortDirection ascending, int offset, int count, string filter, bool global, KeywordItemType type, long? contextId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveSearchSettingsFromGroupByCriteria(long groupId, KeywordItemType type, string filter, bool global);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountSearchSettingsForContext(long contextId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextDTO GetNamedContext(string contextName, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextDTO GetNamedContextForSearchSetting(string contextName, long searchSettingId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextDTO AddContext(ContextDTO context);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountContextsByCriteria(string filter, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountContextsForSearchSetting(long searchSettingId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveNamedContext(string contextName, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveContextsByCriteria(string filter, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<ContextDTO> GetContextsPagedResult(long groupId, ContextSortField field, SortDirection direction, int offset, int count, string filter, long searchSettingId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DetachContextsFromSearchSetting(long searchSettingId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DetachNamedContextFromSearchSetting(long searchSettingId, string contextName, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextDTO AttachNamedContextToSearchSetting(long searchSettingId, string contextName, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	DateTime AttachContextToSearchSetting(long searchSettingId, long contextId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextDTO UpdateContext(ContextDTO context);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	DateTime DetachContextFromSearchSetting(long searchSettingId, long contextId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextExpressionDTO CreateAggregateContextExpressionRoot(ContextDTO context, ExpressionTypes type);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool RemoveContextExpressionSubtree(long parentId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsContextExpression(long parentId, long nodeId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool RemoveContextExpressionSubtreeIncludingParent(long parentId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int GetContextExpressionCount(long parentId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextExpressionDTO AddContextExpressionAggregateNode(long contextId, long parentId, ExpressionTypes type);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ContextExpressionDTO AddContextExpressionAtomicNode(long contextId, long parentId, string key, string value, ExpressionTypes type);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<ContextExpressionDTO> GetContextExpressionTree(long parentId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	DateTime GetKeywordLastChangedTime();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveKeywordsByCriteria(string filter, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountKeywordsByCriteria(string filter, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	KeywordDTO GetKeywordByCriteria(string filter, string keywordName, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	KeywordDTO GetEmptyKeyword(long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveKeywordByCriteria(string keywordName, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	KeywordDTO AddKeyword(KeywordDTO keyword);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<KeywordDTO> GetKeywordPagedResult(KeywordSortField field, SortDirection direction, int offset, int count, string filter, long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	KeywordDTO UpdateKeyword(KeywordDTO keyword);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	KeywordDTO GetKeywordById(long keywordId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	SearchSettingGroupDTO AddSearchSettingGroup(string groupName, string description);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	SearchSettingGroupDTO GetNamedSearchSettingGroup(string groupName);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	SearchSettingGroupDTO UpdateSearchSettingGroup(SearchSettingGroupDTO searchSettingGroup);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveSearchSettingGroups();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveSearchSettingGroupById(long groupId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveNamedSearchSettingGroup(string groupName);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountSearchSettingGroups();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<SearchSettingGroupDTO> GetSearchSettingGroups();
}
