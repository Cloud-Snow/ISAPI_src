using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Resources;
using System.Runtime.CompilerServices;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

[CompilerGenerated]
[DebuggerNonUserCode]
[GeneratedCode("System.Resources.Tools.StronglyTypedResourceBuilder", "2.0.0.0")]
public class ErrorCodeRes
{
	private static ResourceManager resourceMan;

	private static CultureInfo resourceCulture;

	[EditorBrowsable(EditorBrowsableState.Advanced)]
	public static ResourceManager ResourceManager
	{
		get
		{
			if (object.ReferenceEquals(resourceMan, null))
			{
				ResourceManager resourceManager = new ResourceManager("Microsoft.SharePoint.Search.Extended.Administration.Common.ErrorCodeRes", typeof(ErrorCodeRes).Assembly);
				resourceMan = resourceManager;
			}
			return resourceMan;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Advanced)]
	public static CultureInfo Culture
	{
		get
		{
			return resourceCulture;
		}
		set
		{
			resourceCulture = value;
		}
	}

	public static string AuthorityWeightMPRefNotInFullTextIndexError => ResourceManager.GetString("AuthorityWeightMPRefNotInFullTextIndexError", resourceCulture);

	public static string AuthorityWeightMPRefWrongTypeError => ResourceManager.GetString("AuthorityWeightMPRefWrongTypeError", resourceCulture);

	public static string CannotAddCollectionError => ResourceManager.GetString("CannotAddCollectionError", resourceCulture);

	public static string CannotCreateCrawledProperty => ResourceManager.GetString("CannotCreateCrawledProperty", resourceCulture);

	public static string CannotCreateManagedPropertyBoostComponent => ResourceManager.GetString("CannotCreateManagedPropertyBoostComponent", resourceCulture);

	public static string CannotDeleteCrawledPropertyError => ResourceManager.GetString("CannotDeleteCrawledPropertyError", resourceCulture);

	public static string CannotDeleteFullTextIndexRankComponentError => ResourceManager.GetString("CannotDeleteFullTextIndexRankComponentError", resourceCulture);

	public static string CannotDeleteManagedPropertyComponentError => ResourceManager.GetString("CannotDeleteManagedPropertyComponentError", resourceCulture);

	public static string CannotDeletePropsetCategoryMappings => ResourceManager.GetString("CannotDeletePropsetCategoryMappings", resourceCulture);

	public static string CannotDeleteQualityComponetError => ResourceManager.GetString("CannotDeleteQualityComponetError", resourceCulture);

	public static string CannotFindFileError => ResourceManager.GetString("CannotFindFileError", resourceCulture);

	public static string CannotReadFileContentError => ResourceManager.GetString("CannotReadFileContentError", resourceCulture);

	public static string CannotRetrieveCollectionsError => ResourceManager.GetString("CannotRetrieveCollectionsError", resourceCulture);

	public static string CannotRetrievePipelinesError => ResourceManager.GetString("CannotRetrievePipelinesError", resourceCulture);

	public static string CannotSetPropsetCategoryMappings => ResourceManager.GetString("CannotSetPropsetCategoryMappings", resourceCulture);

	public static string CannotUpdateCollectionError => ResourceManager.GetString("CannotUpdateCollectionError", resourceCulture);

	public static string CategoryAlreadyExistsError => ResourceManager.GetString("CategoryAlreadyExistsError", resourceCulture);

	public static string CategoryDoesNotExistsError => ResourceManager.GetString("CategoryDoesNotExistsError", resourceCulture);

	public static string CollectionAlreadyExistsError => ResourceManager.GetString("CollectionAlreadyExistsError", resourceCulture);

	public static string CollectionDoesNotExistError => ResourceManager.GetString("CollectionDoesNotExistError", resourceCulture);

	public static string CollectionNameInvalidError => ResourceManager.GetString("CollectionNameInvalidError", resourceCulture);

	public static string CollectionNameTooLongError => ResourceManager.GetString("CollectionNameTooLongError", resourceCulture);

	public static string ConfigServerNotFoundError => ResourceManager.GetString("ConfigServerNotFoundError", resourceCulture);

	public static string ContextExpressionMissingRootError => ResourceManager.GetString("ContextExpressionMissingRootError", resourceCulture);

	public static string CrawledPropertyDoesNotExistsError => ResourceManager.GetString("CrawledPropertyDoesNotExistsError", resourceCulture);

	public static string CrawledPropertyMappingAlreadyExistError => ResourceManager.GetString("CrawledPropertyMappingAlreadyExistError", resourceCulture);

	public static string CrawledPropertyMappingDisallowedError => ResourceManager.GetString("CrawledPropertyMappingDisallowedError", resourceCulture);

	public static string CreateFullTextIndexRankComponentError => ResourceManager.GetString("CreateFullTextIndexRankComponentError", resourceCulture);

	public static string CreateManagedPropertyBoostComponentError => ResourceManager.GetString("CreateManagedPropertyBoostComponentError", resourceCulture);

	public static string CreateQualityComponentError => ResourceManager.GetString("CreateQualityComponentError", resourceCulture);

	public static string DatabaseMetaDataMissing => ResourceManager.GetString("DatabaseMetaDataMissing", resourceCulture);

	public static string DeleteFullTextIndexMappingError => ResourceManager.GetString("DeleteFullTextIndexMappingError", resourceCulture);

	public static string DeploymentError => ResourceManager.GetString("DeploymentError", resourceCulture);

	public static string DuplicateFullTextIndexMappingError => ResourceManager.GetString("DuplicateFullTextIndexMappingError", resourceCulture);

	public static string DuplicateManagedPropertyNameError => ResourceManager.GetString("DuplicateManagedPropertyNameError", resourceCulture);

	public static string DuplicateQualityWeightError => ResourceManager.GetString("DuplicateQualityWeightError", resourceCulture);

	public static string DuplidatERefinerNameIndexProfileError => ResourceManager.GetString("DuplidatERefinerNameIndexProfileError", resourceCulture);

	public static string ErrorInConfigServerCommunication => ResourceManager.GetString("ErrorInConfigServerCommunication", resourceCulture);

	public static string FallBackReferenceNotExistsError => ResourceManager.GetString("FallBackReferenceNotExistsError", resourceCulture);

	public static string FallBackRefNotInResultError => ResourceManager.GetString("FallBackRefNotInResultError", resourceCulture);

	public static string FreshnessInvalidResolutionError => ResourceManager.GetString("FreshnessInvalidResolutionError", resourceCulture);

	public static string FreshnessMPRefDoesNotExistError => ResourceManager.GetString("FreshnessMPRefDoesNotExistError", resourceCulture);

	public static string FreshnessMPRefWrongTypeError => ResourceManager.GetString("FreshnessMPRefWrongTypeError", resourceCulture);

	public static string FullTextIndexAlreadyExistsError => ResourceManager.GetString("FullTextIndexAlreadyExistsError", resourceCulture);

	public static string FullTextIndexDoesNotExistsError => ResourceManager.GetString("FullTextIndexDoesNotExistsError", resourceCulture);

	public static string FullTextIndexIsDefaultError => ResourceManager.GetString("FullTextIndexIsDefaultError", resourceCulture);

	public static string FullTextIndexIsNotDeletableError => ResourceManager.GetString("FullTextIndexIsNotDeletableError", resourceCulture);

	public static string FullTextIndexNameCollisionError => ResourceManager.GetString("FullTextIndexNameCollisionError", resourceCulture);

	public static string FullTextIndexRankComponentDoesNotExistsError => ResourceManager.GetString("FullTextIndexRankComponentDoesNotExistsError", resourceCulture);

	public static string FullTextIndexRefToAuthorityMPError => ResourceManager.GetString("FullTextIndexRefToAuthorityMPError", resourceCulture);

	public static string FullTextIndexRefToQueryAuthorityError => ResourceManager.GetString("FullTextIndexRefToQueryAuthorityError", resourceCulture);

	public static string IllegalFallbackRef => ResourceManager.GetString("IllegalFallbackRef", resourceCulture);

	public static string IllegalLemmatizeValueForType => ResourceManager.GetString("IllegalLemmatizeValueForType", resourceCulture);

	public static string IndexingEngineError => ResourceManager.GetString("IndexingEngineError", resourceCulture);

	public static string InternalPropertyNamingConflictError => ResourceManager.GetString("InternalPropertyNamingConflictError", resourceCulture);

	public static string InvalidAuthorityWeightComponentError => ResourceManager.GetString("InvalidAuthorityWeightComponentError", resourceCulture);

	public static string InvalidCollectionName => ResourceManager.GetString("InvalidCollectionName", resourceCulture);

	public static string InvalidComponentQualityWeightError => ResourceManager.GetString("InvalidComponentQualityWeightError", resourceCulture);

	public static string InvalidContextWeightError => ResourceManager.GetString("InvalidContextWeightError", resourceCulture);

	public static string InvalidDateTimeResolutionTypeValueError => ResourceManager.GetString("InvalidDateTimeResolutionTypeValueError", resourceCulture);

	public static string InvalidDecimalPrecisionError => ResourceManager.GetString("InvalidDecimalPrecisionError", resourceCulture);

	public static string InvalidDivisorForNumericRefinerError => ResourceManager.GetString("InvalidDivisorForNumericRefinerError", resourceCulture);

	public static string InvalidDocumentProcessingPipelineName => ResourceManager.GetString("InvalidDocumentProcessingPipelineName", resourceCulture);

	public static string InvalidDrillLevelInFullTextIndexError => ResourceManager.GetString("InvalidDrillLevelInFullTextIndexError", resourceCulture);

	public static string InvalidFieldSepLengthInFullTextIndexError => ResourceManager.GetString("InvalidFieldSepLengthInFullTextIndexError", resourceCulture);

	public static string InvalidFreshnessWeightError => ResourceManager.GetString("InvalidFreshnessWeightError", resourceCulture);

	public static string InvalidFullTextIndexManagedPropertyWeightError => ResourceManager.GetString("InvalidFullTextIndexManagedPropertyWeightError", resourceCulture);

	public static string InvalidFullTextIndexMappingNoLocalFieldsError => ResourceManager.GetString("InvalidFullTextIndexMappingNoLocalFieldsError", resourceCulture);

	public static string InvalidFullTextIndexNameError => ResourceManager.GetString("InvalidFullTextIndexNameError", resourceCulture);

	public static string InvalidFullTextIndexNameForMPMappingError => ResourceManager.GetString("InvalidFullTextIndexNameForMPMappingError", resourceCulture);

	public static string InvalidFullTextIndexRankProfileReferenceError => ResourceManager.GetString("InvalidFullTextIndexRankProfileReferenceError", resourceCulture);

	public static string InvalidImportanceLevelInFullTextIndexError => ResourceManager.GetString("InvalidImportanceLevelInFullTextIndexError", resourceCulture);

	public static string InvalidIntervalsForNumericRefinerError => ResourceManager.GetString("InvalidIntervalsForNumericRefinerError", resourceCulture);

	public static string InvalidLocalFieldImportanceLevelInFullTextIndexError => ResourceManager.GetString("InvalidLocalFieldImportanceLevelInFullTextIndexError", resourceCulture);

	public static string InvalidManagedPropertyBoostAmountError => ResourceManager.GetString("InvalidManagedPropertyBoostAmountError", resourceCulture);

	public static string InvalidManagedPropertyBoostFormatError => ResourceManager.GetString("InvalidManagedPropertyBoostFormatError", resourceCulture);

	public static string InvalidManagedPropertyBoostWeightError => ResourceManager.GetString("InvalidManagedPropertyBoostWeightError", resourceCulture);

	public static string InvalidManagedPropertyNameError => ResourceManager.GetString("InvalidManagedPropertyNameError", resourceCulture);

	public static string InvalidManagedPropertyReferenceError => ResourceManager.GetString("InvalidManagedPropertyReferenceError", resourceCulture);

	public static string InvalidManagedPropertySortableTypeError => ResourceManager.GetString("InvalidManagedPropertySortableTypeError", resourceCulture);

	public static string InvalidManagedPropertySummaryTypeError => ResourceManager.GetString("InvalidManagedPropertySummaryTypeError", resourceCulture);

	public static string InvalidManagedTypeValueError => ResourceManager.GetString("InvalidManagedTypeValueError", resourceCulture);

	public static string InvalidMaxIndexSizeError => ResourceManager.GetString("InvalidMaxIndexSizeError", resourceCulture);

	public static string InvalidMaxResultSizeError => ResourceManager.GetString("InvalidMaxResultSizeError", resourceCulture);

	public static string InvalidMPImportanceLevelLocalFieldMappingError => ResourceManager.GetString("InvalidMPImportanceLevelLocalFieldMappingError", resourceCulture);

	public static string InvalidMPImportanceLevelMappingError => ResourceManager.GetString("InvalidMPImportanceLevelMappingError", resourceCulture);

	public static string InvalidNumericRefinerResolutionError => ResourceManager.GetString("InvalidNumericRefinerResolutionError", resourceCulture);

	public static string InvalidOperationError => ResourceManager.GetString("InvalidOperationError", resourceCulture);

	public static string InvalidParameterSet => ResourceManager.GetString("InvalidParameterSet", resourceCulture);

	public static string InvalidPersistedDictionaryNameError => ResourceManager.GetString("InvalidPersistedDictionaryNameError", resourceCulture);

	public static string InvalidPipelineName => ResourceManager.GetString("InvalidPipelineName", resourceCulture);

	public static string InvalidPositionStopWordThresholdError => ResourceManager.GetString("InvalidPositionStopWordThresholdError", resourceCulture);

	public static string InvalidPropsetError => ResourceManager.GetString("InvalidPropsetError", resourceCulture);

	public static string InvalidProximityWeightError => ResourceManager.GetString("InvalidProximityWeightError", resourceCulture);

	public static string InvalidQualityWeightError => ResourceManager.GetString("InvalidQualityWeightError", resourceCulture);

	public static string InvalidQueryAuthorityWeightError => ResourceManager.GetString("InvalidQueryAuthorityWeightError", resourceCulture);

	public static string InvalidRankFieldWeightError => ResourceManager.GetString("InvalidRankFieldWeightError", resourceCulture);

	public static string InvalidRankProfileNameCaseError => ResourceManager.GetString("InvalidRankProfileNameCaseError", resourceCulture);

	public static string InvalidRefinerNameIndexProfileError => ResourceManager.GetString("InvalidRefinerNameIndexProfileError", resourceCulture);

	public static string InvalidResultViewPropertyReferenceError => ResourceManager.GetString("InvalidResultViewPropertyReferenceError", resourceCulture);

	public static string InvalidStopWordThresholdError => ResourceManager.GetString("InvalidStopWordThresholdError", resourceCulture);

	public static string InvalidSubstringValueForFullTextIndexError => ResourceManager.GetString("InvalidSubstringValueForFullTextIndexError", resourceCulture);

	public static string InvalidSubstringValueForMPError => ResourceManager.GetString("InvalidSubstringValueForMPError", resourceCulture);

	public static string KeywordAddToFilteredCollectionError => ResourceManager.GetString("KeywordAddToFilteredCollectionError", resourceCulture);

	public static string KeywordAlreadyExistsError => ResourceManager.GetString("KeywordAlreadyExistsError", resourceCulture);

	public static string KeywordExistsAsSynonymError => ResourceManager.GetString("KeywordExistsAsSynonymError", resourceCulture);

	public static string KeywordExpressionNotNodeUsageError => ResourceManager.GetString("KeywordExpressionNotNodeUsageError", resourceCulture);

	public static string KeywordInvalidOperationError => ResourceManager.GetString("KeywordInvalidOperationError", resourceCulture);

	public static string LastModifiedNotIncludedInResponseError => ResourceManager.GetString("LastModifiedNotIncludedInResponseError", resourceCulture);

	public static string ManagedPropertyAlreadyExistsError => ResourceManager.GetString("ManagedPropertyAlreadyExistsError", resourceCulture);

	public static string ManagedPropertyBoostComponentDoesNotExistsError => ResourceManager.GetString("ManagedPropertyBoostComponentDoesNotExistsError", resourceCulture);

	public static string ManagedPropertyBoostRefsUknownMPError => ResourceManager.GetString("ManagedPropertyBoostRefsUknownMPError", resourceCulture);

	public static string ManagedPropertyDoesNotExistError => ResourceManager.GetString("ManagedPropertyDoesNotExistError", resourceCulture);

	public static string ManagedPropertyLemmatizedAndSubstringIncompatibleError => ResourceManager.GetString("ManagedPropertyLemmatizedAndSubstringIncompatibleError", resourceCulture);

	public static string ManagedPropertyNotTypeTextError => ResourceManager.GetString("ManagedPropertyNotTypeTextError", resourceCulture);

	public static string ManagedPropertySubstringSettingUnmappableError => ResourceManager.GetString("ManagedPropertySubstringSettingUnmappableError", resourceCulture);

	public static string ManagedProperyIsNotDeletableError => ResourceManager.GetString("ManagedProperyIsNotDeletableError", resourceCulture);

	public static string MiddlewareCallError => ResourceManager.GetString("MiddlewareCallError", resourceCulture);

	public static string MiddlewareResolveError => ResourceManager.GetString("MiddlewareResolveError", resourceCulture);

	public static string MissingCrawledPropertyParameterError => ResourceManager.GetString("MissingCrawledPropertyParameterError", resourceCulture);

	public static string MissingDrillLevelForFullTextIndexError => ResourceManager.GetString("MissingDrillLevelForFullTextIndexError", resourceCulture);

	public static string MissingImportanceLevelsError => ResourceManager.GetString("MissingImportanceLevelsError", resourceCulture);

	public static string MPOfWrongTypeForFullTextIndexError => ResourceManager.GetString("MPOfWrongTypeForFullTextIndexError", resourceCulture);

	public static string MultipleDefaultFullTextIndexesError => ResourceManager.GetString("MultipleDefaultFullTextIndexesError", resourceCulture);

	public static string MultipleDefaultRankProfileError => ResourceManager.GetString("MultipleDefaultRankProfileError", resourceCulture);

	public static string MultipleManagedPropertyFullTextIndexRankError => ResourceManager.GetString("MultipleManagedPropertyFullTextIndexRankError", resourceCulture);

	public static string MultipleMPLocalFieldRefInFullTextIndexError => ResourceManager.GetString("MultipleMPLocalFieldRefInFullTextIndexError", resourceCulture);

	public static string MultipleMPRefInFullTextIndexError => ResourceManager.GetString("MultipleMPRefInFullTextIndexError", resourceCulture);

	public static string MultipleOccsMPReferenceResultViewError => ResourceManager.GetString("MultipleOccsMPReferenceResultViewError", resourceCulture);

	public static string NoAuthorityMPRefError => ResourceManager.GetString("NoAuthorityMPRefError", resourceCulture);

	public static string NoMPRefForAuthorityWeightError => ResourceManager.GetString("NoMPRefForAuthorityWeightError", resourceCulture);

	public static string NoMPRefForFreshnessError => ResourceManager.GetString("NoMPRefForFreshnessError", resourceCulture);

	public static string NoMPWithImportanceLevelInFullTextIndexError => ResourceManager.GetString("NoMPWithImportanceLevelInFullTextIndexError", resourceCulture);

	public static string NonEvenManagedPropertyBoostFormatError => ResourceManager.GetString("NonEvenManagedPropertyBoostFormatError", resourceCulture);

	public static string NonExistentManagedPropertyRefInFullTextIndexError => ResourceManager.GetString("NonExistentManagedPropertyRefInFullTextIndexError", resourceCulture);

	public static string NonExistingRankmodelTemplateFileError => ResourceManager.GetString("NonExistingRankmodelTemplateFileError", resourceCulture);

	public static string NonUniqueRankProfileNameError => ResourceManager.GetString("NonUniqueRankProfileNameError", resourceCulture);

	public static string NoPipelineExistsError => ResourceManager.GetString("NoPipelineExistsError", resourceCulture);

	public static string NotCompaitbleManagedPropertyRefInFullTextIndexError => ResourceManager.GetString("NotCompaitbleManagedPropertyRefInFullTextIndexError", resourceCulture);

	public static string NoWebClusterExistsError => ResourceManager.GetString("NoWebClusterExistsError", resourceCulture);

	public static string NumericRefinerInvalidConversionSpecifierError => ResourceManager.GetString("NumericRefinerInvalidConversionSpecifierError", resourceCulture);

	public static string NumericRefinerMPIncompatibleNumericTypeError => ResourceManager.GetString("NumericRefinerMPIncompatibleNumericTypeError", resourceCulture);

	public static string NumericRefinerMPReferenceDoesNotExistError => ResourceManager.GetString("NumericRefinerMPReferenceDoesNotExistError", resourceCulture);

	public static string PersistedDictionaryAlreadyExistsError => ResourceManager.GetString("PersistedDictionaryAlreadyExistsError", resourceCulture);

	public static string PersistedDictionaryDoesNotExistError => ResourceManager.GetString("PersistedDictionaryDoesNotExistError", resourceCulture);

	public static string PersistedDictionaryEntryAlreadyExistsError => ResourceManager.GetString("PersistedDictionaryEntryAlreadyExistsError", resourceCulture);

	public static string PersistedDictionaryEntryNotFoundError => ResourceManager.GetString("PersistedDictionaryEntryNotFoundError", resourceCulture);

	public static string PersistenceError => ResourceManager.GetString("PersistenceError", resourceCulture);

	public static string PromotedItemAlreadyExistsError => ResourceManager.GetString("PromotedItemAlreadyExistsError", resourceCulture);

	public static string PropsetAlreadHasCateogryMappingError => ResourceManager.GetString("PropsetAlreadHasCateogryMappingError", resourceCulture);

	public static string QualityComponentDoesNotExistsError => ResourceManager.GetString("QualityComponentDoesNotExistsError", resourceCulture);

	public static string QualityWeightMPNotExistsOrWrongTypeError => ResourceManager.GetString("QualityWeightMPNotExistsOrWrongTypeError", resourceCulture);

	public static string QueryAuthorityMPRefNotInFullTextIndexMappingsError => ResourceManager.GetString("QueryAuthorityMPRefNotInFullTextIndexMappingsError", resourceCulture);

	public static string QueryAuthorityMPRefWrongTypeError => ResourceManager.GetString("QueryAuthorityMPRefWrongTypeError", resourceCulture);

	public static string RankFieldWeightNotMappedToFullTextIndexError => ResourceManager.GetString("RankFieldWeightNotMappedToFullTextIndexError", resourceCulture);

	public static string RankProfileAlreadyExistsError => ResourceManager.GetString("RankProfileAlreadyExistsError", resourceCulture);

	public static string RankProfileDoesNotExistsError => ResourceManager.GetString("RankProfileDoesNotExistsError", resourceCulture);

	public static string RankProfileIsDefaultError => ResourceManager.GetString("RankProfileIsDefaultError", resourceCulture);

	public static string RankProfileManagedPropertyNameOverlapError => ResourceManager.GetString("RankProfileManagedPropertyNameOverlapError", resourceCulture);

	public static string RecordNotExistsError => ResourceManager.GetString("RecordNotExistsError", resourceCulture);

	public static string RefinerConfigurationDoesNotExistsError => ResourceManager.GetString("RefinerConfigurationDoesNotExistsError", resourceCulture);

	public static string RefinerConfigurationNotEnabledError => ResourceManager.GetString("RefinerConfigurationNotEnabledError", resourceCulture);

	public static string RefinerContainsTooManyMPModifiersError => ResourceManager.GetString("RefinerContainsTooManyMPModifiersError", resourceCulture);

	public static string RefinerContainsTooManyMPNotModifierError => ResourceManager.GetString("RefinerContainsTooManyMPNotModifierError", resourceCulture);

	public static string RefinerModifierMPReferenceDoesNotExistError => ResourceManager.GetString("RefinerModifierMPReferenceDoesNotExistError", resourceCulture);

	public static string RefinerMPModifierReferenceNotQueryable => ResourceManager.GetString("RefinerMPModifierReferenceNotQueryable", resourceCulture);

	public static string RefinerMPReferenceDoesNotExistError => ResourceManager.GetString("RefinerMPReferenceDoesNotExistError", resourceCulture);

	public static string RefinerMPReferenceNotQueryable => ResourceManager.GetString("RefinerMPReferenceNotQueryable", resourceCulture);

	public static string ReservedKeywordTerm => ResourceManager.GetString("ReservedKeywordTerm", resourceCulture);

	public static string ReservedManagedPropertyNameError => ResourceManager.GetString("ReservedManagedPropertyNameError", resourceCulture);

	public static string ReservedResultNameError => ResourceManager.GetString("ReservedResultNameError", resourceCulture);

	public static string ResourceCheckExistenceError => ResourceManager.GetString("ResourceCheckExistenceError", resourceCulture);

	public static string ResourceConnectionError => ResourceManager.GetString("ResourceConnectionError", resourceCulture);

	public static string ResourceDeleteError => ResourceManager.GetString("ResourceDeleteError", resourceCulture);

	public static string ResourceDownloadError => ResourceManager.GetString("ResourceDownloadError", resourceCulture);

	public static string ResourceGetTimestampError => ResourceManager.GetString("ResourceGetTimestampError", resourceCulture);

	public static string ResourceInvalidFolderPathError => ResourceManager.GetString("ResourceInvalidFolderPathError", resourceCulture);

	public static string ResourceInvalidPathError => ResourceManager.GetString("ResourceInvalidPathError", resourceCulture);

	public static string ResourceListError => ResourceManager.GetString("ResourceListError", resourceCulture);

	public static string ResourceNameNotIncludedInResponseError => ResourceManager.GetString("ResourceNameNotIncludedInResponseError", resourceCulture);

	public static string ResourceTypeNotIncludedInResponseError => ResourceManager.GetString("ResourceTypeNotIncludedInResponseError", resourceCulture);

	public static string ResourceUploadError => ResourceManager.GetString("ResourceUploadError", resourceCulture);

	public static string ResultNameCasingError => ResourceManager.GetString("ResultNameCasingError", resourceCulture);

	public static string ResultViewWrongFallbackReferenceError => ResourceManager.GetString("ResultViewWrongFallbackReferenceError", resourceCulture);

	public static string SchemaColdUpdateRequired => ResourceManager.GetString("SchemaColdUpdateRequired", resourceCulture);

	public static string SchemaLukeWarmUpdateRequired => ResourceManager.GetString("SchemaLukeWarmUpdateRequired", resourceCulture);

	public static string SearchSettingAlreadyExistsError => ResourceManager.GetString("SearchSettingAlreadyExistsError", resourceCulture);

	public static string SearchSettingDoesNotExistsError => ResourceManager.GetString("SearchSettingDoesNotExistsError", resourceCulture);

	public static string SearchSettingGroupAlreadyExistsError => ResourceManager.GetString("SearchSettingGroupAlreadyExistsError", resourceCulture);

	public static string SearchSettingGroupDoesNotExistError => ResourceManager.GetString("SearchSettingGroupDoesNotExistError", resourceCulture);

	public static string SynonymAlreadyExistsError => ResourceManager.GetString("SynonymAlreadyExistsError", resourceCulture);

	public static string SynonymExistsAsKeywordError => ResourceManager.GetString("SynonymExistsAsKeywordError", resourceCulture);

	public static string SynonymExistsAsSynonymForAnotherKeywordError => ResourceManager.GetString("SynonymExistsAsSynonymForAnotherKeywordError", resourceCulture);

	public static string TooManyMPRefInFullTextIndexError => ResourceManager.GetString("TooManyMPRefInFullTextIndexError", resourceCulture);

	public static string UnableToAddPropsetCategoryMappingError => ResourceManager.GetString("UnableToAddPropsetCategoryMappingError", resourceCulture);

	public static string UnableToDeletePropsetCategoryMappingError => ResourceManager.GetString("UnableToDeletePropsetCategoryMappingError", resourceCulture);

	public static string UnableToGetCrawledPropertyError => ResourceManager.GetString("UnableToGetCrawledPropertyError", resourceCulture);

	public static string UnableToResumeFeedingError => ResourceManager.GetString("UnableToResumeFeedingError", resourceCulture);

	public static string UnKnownError => ResourceManager.GetString("UnKnownError", resourceCulture);

	public static string UnsupportedSortField => ResourceManager.GetString("UnsupportedSortField", resourceCulture);

	public static string VariableNotSet => ResourceManager.GetString("VariableNotSet", resourceCulture);

	public static string WCFCommunicationError => ResourceManager.GetString("WCFCommunicationError", resourceCulture);

	public static string WrongRankmodelTemplateNameError => ResourceManager.GetString("WrongRankmodelTemplateNameError", resourceCulture);

	internal ErrorCodeRes()
	{
	}
}
