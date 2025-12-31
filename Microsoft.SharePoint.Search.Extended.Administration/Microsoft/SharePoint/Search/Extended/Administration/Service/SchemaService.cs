using System;
using System.Collections.Generic;
using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
[ServiceKnownType(typeof(CategoryDTO))]
[ServiceKnownType(typeof(CrawledPropertyDTO))]
[ServiceKnownType(typeof(FullTextIndexDTO))]
[ServiceKnownType(typeof(ManagedPropertyDTO))]
[ServiceKnownType(typeof(RefinerConfigurationDTO))]
internal interface SchemaService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<ManagedPropertyDTO> GetAllManagedProperties();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<CategoryDTO> GetAllCategories();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<FullTextIndexDTO> GetAllFullTextIndecies();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<RankProfileDTO> GetAllRankProfiles();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<CrawledPropertyDTO> GetQueryCrawledProperties(string filter, int offset, int count);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ManagedPropertyDTO CreateManagedProperty(string Name, string Description, int type, bool queryable, int sortableType, bool enableLemmatization, int SummaryType, bool mappingDisallowed, bool deleteDisallowed);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void SetResultFallback(long ManagedPropertyId, string ResultFallBackName);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ManagedPropertyDTO CreateManagedPropertyMinimal(string Name, string Description, int type);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteManagedProperty(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateManagedProperty(ManagedPropertyDTO managedProperty);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<CrawledPropertyDTO> GetCrawledPropertyMappings(long id);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void SetCrawledPropertyMappings(long id, IList<CrawledPropertyDTO> cpm);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsManagedProperty(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ManagedPropertyDTO GetManagedProperty(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ManagedPropertyDTO GetManagedPropertyById(long id);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	RefinerConfigurationDTO SetRefinerConfiguration(long ManagedPropertyId, RefinerConfigurationDTO Refiner);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	RefinerConfigurationDTO GetRefinerConfiguration(long ManagedPropertyId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<FullTextIndexMappingDTO> GetFullTextIndexMappings(long ManagedPropertyId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteFullTextIndexMapping(FullTextIndexMappingDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	FullTextIndexMappingDTO CreateFullTextIndexMapping(long MangedProperyId, long FullTextIndexId, int ImportanceLevel);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	FullTextIndexDTO CreateFullTextIndexMinimal(string name, string description);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	FullTextIndexDTO CreateFullTextIndex(string name, string description, bool lemmatizationEnabled, bool deleteDisallowed);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void MakeDefaultFullTextIndex(string FullTextIndexName);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteFullTextIndex(string FullTextIndexName);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateFullTextIndex(FullTextIndexDTO fullTextIndex);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<ManagedPropertyDTO> GetMappingsForLevel(long fullTextIndexId, int importanceLevel);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsFullTextIndex(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	FullTextIndexDTO GetFullTextIndex(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	CrawledPropertyDTO CreateCrawledProperty(string propertyName, Guid propset, int variantType);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool CreateCrawledPropertySimple(string crawledProperty);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool CreateCrawledProperties(IList<string> crawledProperties);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<ManagedPropertyDTO> GetMappedManagedProperties(long CrawledPropertyID);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateCrawledProperty(CrawledPropertyDTO crawledProperty);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	CategoryDTO CreateCategoryProperty(string name, Guid Propset);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	CategoryDTO GetCategory(Guid propset);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	CategoryDTO GetCategoryByName(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsCategory(Guid propset);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsCategoryByName(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteCategory(long CategoryId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteUnmappedProperties(long CategoryId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<CrawledPropertyDTO> GetUnmappedCrawledProperties(long CategoryId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<CrawledPropertyDTO> GetAllCrawledProperties(long CategoryId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int GetAllCrawledPropertiesCount(long CategoryId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	CrawledPropertyDTO GetCrawledProperty(Guid propset, string CrawledPropertyName, int variantType);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<CrawledPropertyDTO> QueryCrawledProperties(string CategoryName, string filter, int offset, int count);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateCategory(CategoryDTO category);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<Guid> GetPropsetCategoryMappings(long CategoryId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void SetPropsetCategoryMappings(long CategoryId, IList<Guid> propsets);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	RankProfileDTO CreateRankProfileWithDefaults(string Name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	RankProfileDTO CreateRankProfile(string Name, RankProfileDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsRankProfile(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	RankProfileDTO GetRankProfile(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void MakeDefaultRankProfile(long RankProfileId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<QualityComponentDTO> GetQualityComponentCollection(long RankProfileId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	QualityComponentDTO CreateQualityComponent(long RankProfileId, string ManagedPropertyName, int Weight);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<FullTextIndexRankComponentDTO> GetFullTextIndexRankCollection(long RankProfileId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	FullTextIndexRankComponentDTO CreateFullTextIndexRankComponent(long RankProfileId, string FullTextIndexReference);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ManagedPropertyDTO GetFreshnessManagedPropertyReference(long RankProfileId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void SetFreshnessManagedPropertyReference(long RankProfileId, string ManagedPropertyName);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IList<ManagedPropertyBoostComponentDTO> GetManagedPropertyBoostCollection(long RankProfileId);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ManagedPropertyBoostComponentDTO CreateManagedPropertyBoostComponent(long RankProfileId, string ManagedPropertyName, string BoostValue);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateRankProfile(RankProfileDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteRankProfile(RankProfileDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateManagedPropertyBoostComponent(long RankProfileId, ManagedPropertyBoostComponentDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteManagedPropertyBoostComponent(long RankProfileId, ManagedPropertyBoostComponentDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void SetImportanceLevelWeight(long RankProfileId, long FullTextIndexId, int ImportanceLevel, int Weight);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int GetImportanceLevelWeight(long RankProfileId, long FullTextIndexId, int ImportanceLevel);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateFullTextIndexRankComponent(long RankProfileId, FullTextIndexRankComponentDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteFullTextIndexRankComponent(long RankProfileId, FullTextIndexRankComponentDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void UpdateQualityComponent(long RankProfileId, QualityComponentDTO dto);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void DeleteQualityComponent(long RankProfileId, QualityComponentDTO dto);
}
