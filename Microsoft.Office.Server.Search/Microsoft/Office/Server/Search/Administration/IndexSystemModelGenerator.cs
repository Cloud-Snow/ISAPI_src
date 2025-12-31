using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Ceres.Flighting;
using Microsoft.Ceres.SearchCore.Admin.Config;
using Microsoft.Ceres.SearchCore.Admin.Model;
using Microsoft.Ceres.SearchCore.Utils.Topology;

namespace Microsoft.Office.Server.Search.Administration;

internal class IndexSystemModelGenerator
{
	public delegate ITenant[] GetTenantModels(Microsoft.Office.Server.Search.Administration.ISchemaDatabase database, IDictionary<string, ICrawledPropertyCategory> propertySets, string indexName);

	private const string FsIndexName = "FSIndex";

	private static void AddFastServerIndex(IndexSystemModel model, IInternalSearchServiceApplication searchApplication, SearchIndexSystemInfo info)
	{
		List<IndexSystemIndex> list = new List<IndexSystemIndex>();
		list.Add(new IndexSystemIndex
		{
			Name = "FSIndex",
			Type = IndexSystemIndexType.FastServer
		});
		if (info.QueryDisabled)
		{
			list[0].Options = new string[1] { "query_mode=simple" };
		}
		model.Features = IndexSystemFeatures.None;
		model.Indexes = list.ToArray();
		IndexSystemOptions indexSystemOptions = new IndexSystemOptions(model.Options);
		indexSystemOptions.JournalBufferSize = 67108864;
		indexSystemOptions.IndexRouterDocumentQueueSize = 33554432;
		IndexSystemOptions indexSystemOptions2 = indexSystemOptions;
		object setting = searchApplication.GetSetting("config:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_LeaveBehind_Timeout);
		if (setting is int)
		{
			indexSystemOptions2.LeaveBehindTimoutInSeconds = (int)setting;
		}
		object setting2 = searchApplication.GetSetting("config:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_LeaveBehind_OptimisticTimeout);
		if (setting2 is int)
		{
			indexSystemOptions2.OptimisticLeaveBehindTimeoutInSeconds = (int)setting2;
		}
		int? num = searchApplication.GetSetting("schema:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_MasterMerge_MaxMasterPartSize) as int?;
		if (num.HasValue)
		{
			indexSystemOptions2.MaximalMasterPartSize = num.Value;
		}
		int? num2 = searchApplication.GetSetting("schema:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_MasterMerge_MaxMasterPartSizePercentage) as int?;
		if (num2.HasValue && VariantConfiguration.IsFeatureEnabled(ExpFeatureId.SizePercentageMultiMasterMerge))
		{
			indexSystemOptions2.MaxMasterMergeIndexSizePercentage = num2.Value;
		}
		float? num3 = searchApplication.GetSetting("schema:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_MasterMerge_MultiMasterMergeForceMasterMergeRatio) as float?;
		if (num3.HasValue)
		{
			indexSystemOptions2.MasterMergeTriggerRatioPercentage = (int)num3.Value;
		}
		float? num4 = searchApplication.GetSetting("schema:" + Microsoft.Office.Server.Search.Administration.SearchSetting.Setting_MasterMerge_ForceMasterMergeExlistRatio) as float?;
		if (num4.HasValue)
		{
			indexSystemOptions2.MasterMergeTriggerExclusionListedRatioPercentage = (int)num4.Value;
		}
		indexSystemOptions2.UseMappingAwareSchemaCatalog = true;
		model.Options = indexSystemOptions2;
	}

	private static void AddGraphServerIndex(IndexSystemModel model)
	{
		List<IndexSystemIndex> list = new List<IndexSystemIndex>();
		list.Add(new IndexSystemIndex
		{
			Name = "GraphIndex",
			Type = IndexSystemIndexType.GraphServer
		});
		model.Features = IndexSystemFeatures.None;
		model.Indexes = list.ToArray();
		IndexSystemOptions indexSystemOptions = new IndexSystemOptions(model.Options);
		indexSystemOptions.JournalBufferSize = 67108864;
		indexSystemOptions.IndexRouterDocumentQueueSize = 33554432;
		indexSystemOptions.UseMappingAwareSchemaCatalog = true;
		IndexSystemOptions options = indexSystemOptions;
		model.Options = options;
	}

	private static IList<IIndexSystemField> GetFields(ManagedPropertyCollection allManagedProperties, string indexName, IDictionary<int, IList<string>> aliases)
	{
		List<IIndexSystemField> list = new List<IIndexSystemField>();
		foreach (ManagedProperty allManagedProperty in allManagedProperties)
		{
			string[] indexes = new string[0];
			if (allManagedProperty.Searchable || allManagedProperty.EnabledForScoping || allManagedProperty.Retrievable || allManagedProperty.Refinable || allManagedProperty.Queryable || allManagedProperty.Sortable)
			{
				indexes = new string[1] { indexName };
			}
			list.Add(new IndexSystemField
			{
				Name = allManagedProperty.Name,
				Pid = allManagedProperty.PID,
				Indexes = indexes,
				Type = ConvertType(allManagedProperty.ManagedType),
				Searchable = allManagedProperty.FullTextQueriable,
				Queryable = (allManagedProperty.Queryable || allManagedProperty.EnabledForScoping),
				Retrievable = allManagedProperty.Retrievable,
				Refiner = ConvertRefinerConfig(allManagedProperty),
				Sortable = ConvertSortableType(allManagedProperty),
				Aliases = (aliases.TryGetValue(allManagedProperty.PID, out var value) ? value.ToArray() : new string[0]),
				UpdateGroup = allManagedProperty.UpdateGroup,
				TokenNormalization = allManagedProperty.TokenNormalization,
				NameNormalized = allManagedProperty.NameNormalized,
				NickNameExpansion = allManagedProperty.NicknameExpansion,
				NoWordBreaker = allManagedProperty.NoWordBreaker,
				UsePronunciationString = allManagedProperty.UsePronunciationString,
				MaxIndexSize = allManagedProperty.MaxCharactersInPropertyStoreIndex,
				MaxResultSize = allManagedProperty.MaxCharactersInPropertyStoreForRetrieval,
				Decimals = allManagedProperty.DecimalPlaces,
				RespectPriority = allManagedProperty.RespectPriority,
				RemoveDuplicates = allManagedProperty.RemoveDuplicates,
				HasMultipleValues = allManagedProperty.HasMultipleValues,
				MaxNumberOfValues = allManagedProperty.MaxNumberOfValues,
				ExtraProperties = (allManagedProperty.ExtraProperties ?? string.Empty),
				FullTextIndex = allManagedProperty.FullTextIndex,
				Context = allManagedProperty.Context,
				UseAAMapping = allManagedProperty.UseAAMMapping,
				URLNormalization = allManagedProperty.URLNormalization,
				ResultFallback = ((allManagedProperty.ResultFallback > 0) ? FindPropertyName(allManagedProperty.ResultFallback, allManagedProperties) : null),
				EntityExtractorBitMap = allManagedProperty.EntityExtractorBitMap,
				IncludeInAlertSignature = allManagedProperty.IncludeInAlertSignature,
				IndexOptions = allManagedProperty.IndexOptions,
				SafeForAnonymous = allManagedProperty.SafeForAnonymous
			});
		}
		return list;
	}

	private static IDictionary<Guid, IDictionary<string, IList<ICrawledPropertyMapping>>> GenerateMappingsCount(Schema schema)
	{
		Dictionary<int, int> dictionary = new Dictionary<int, int>();
		Dictionary<Guid, IDictionary<string, IList<ICrawledPropertyMapping>>> dictionary2 = new Dictionary<Guid, IDictionary<string, IList<ICrawledPropertyMapping>>>();
		foreach (Mapping propertyMapping in schema.GetPropertyMappings())
		{
			if (!dictionary2.TryGetValue(propertyMapping.CrawledPropset, out var value))
			{
				value = new Dictionary<string, IList<ICrawledPropertyMapping>>();
				dictionary2.Add(propertyMapping.CrawledPropset, value);
			}
			if (!value.TryGetValue(propertyMapping.CrawledPropertyName, out var value2))
			{
				value2 = new List<ICrawledPropertyMapping>();
				value.Add(propertyMapping.CrawledPropertyName, value2);
			}
			if (!dictionary.ContainsKey(propertyMapping.ManagedPid))
			{
				dictionary[propertyMapping.ManagedPid] = 1;
			}
			else
			{
				dictionary[propertyMapping.ManagedPid]++;
			}
			value2.Add(new CrawledPropertyMapping
			{
				MappingPriority = dictionary[propertyMapping.ManagedPid] * 10,
				Pid = propertyMapping.ManagedPid
			});
		}
		return dictionary2;
	}

	private static Dictionary<Guid, IList<ICrawledPropertyConfig>> BuildPropsetToCrawledPropertyMapping(Schema schema, IDictionary<Guid, IDictionary<string, IList<ICrawledPropertyMapping>>> allMappings)
	{
		Dictionary<Guid, IList<ICrawledPropertyConfig>> dictionary = new Dictionary<Guid, IList<ICrawledPropertyConfig>>();
		foreach (KeyValuePair<Guid, IDictionary<string, IList<ICrawledPropertyMapping>>> allMapping in allMappings)
		{
			if (!dictionary.TryGetValue(allMapping.Key, out var value))
			{
				value = new List<ICrawledPropertyConfig>();
				dictionary.Add(allMapping.Key, value);
			}
			foreach (KeyValuePair<string, IList<ICrawledPropertyMapping>> item in allMapping.Value)
			{
				value.Add(new CrawledPropertyConfig
				{
					Name = item.Key,
					Mappings = item.Value.ToArray()
				});
			}
		}
		foreach (CrawledProperty locallyReferencedGlobalCrawledProperty in schema.Database.GetLocallyReferencedGlobalCrawledProperties(schema))
		{
			if (!dictionary.TryGetValue(locallyReferencedGlobalCrawledProperty.Propset, out var value2))
			{
				value2 = new List<ICrawledPropertyConfig>();
				dictionary.Add(locallyReferencedGlobalCrawledProperty.Propset, value2);
			}
			value2.Add(new CrawledPropertyConfig
			{
				Name = locallyReferencedGlobalCrawledProperty.Name,
				NameEnum = locallyReferencedGlobalCrawledProperty.IsNameEnum,
				MapToContents = locallyReferencedGlobalCrawledProperty.IsMappedToContents,
				Mappings = new ICrawledPropertyMapping[0]
			});
		}
		return dictionary;
	}

	private static IList<ICrawledPropertyCategory> CreateCategories(Schema schema, Dictionary<Guid, IList<ICrawledPropertyConfig>> propertiesInCategories, Dictionary<string, ICrawledPropertyCategory> propSets)
	{
		List<ICrawledPropertyCategory> list = new List<ICrawledPropertyCategory>();
		foreach (Category value2 in schema.GetPropSets().Values)
		{
			if (value2.propsets.Count != 1)
			{
				continue;
			}
			CrawledPropertyCategory crawledPropertyCategory = new CrawledPropertyCategory();
			crawledPropertyCategory.Name = value2.Name;
			crawledPropertyCategory.AutoCreateManaged = value2.AutoCreateNewManagedProperties;
			crawledPropertyCategory.MapToContent = value2.MapToContents;
			crawledPropertyCategory.Queryable = value2.Queryable;
			crawledPropertyCategory.Searchable = value2.FullTextQueriable;
			crawledPropertyCategory.Retrievable = value2.Retrievable;
			crawledPropertyCategory.DiscoverNewProperties = value2.DiscoverNewProperties;
			crawledPropertyCategory.MatchExistingManagedProperty = value2.MatchExistingManagedProperty;
			crawledPropertyCategory.MatchIgnorePrefix = value2.MatchIgnorePrefix;
			crawledPropertyCategory.MatchIgnoreSuffix = value2.MatchIgnoreSuffix;
			crawledPropertyCategory.MaxIndexSize = value2.MaxIndexedStringLength;
			crawledPropertyCategory.HasMultipleValues = value2.MultipleValues;
			CrawledPropertyCategory other = crawledPropertyCategory;
			List<CrawledProperty> source = value2.GetAllCrawledProperties().ToList();
			foreach (Guid propset in value2.propsets)
			{
				CrawledPropertyCategory crawledPropertyCategory2 = new CrawledPropertyCategory(other);
				crawledPropertyCategory2.PropSet = propset.ToString();
				crawledPropertyCategory2.Properties = (propertiesInCategories.TryGetValue(propset, out var value) ? value.ToArray() : new ICrawledPropertyConfig[0]);
				CrawledPropertyCategory crawledPropertyCategory3 = crawledPropertyCategory2;
				List<ICrawledPropertyConfig> list2 = new List<ICrawledPropertyConfig>();
				Dictionary<string, ICrawledPropertyConfig> dictionary = new Dictionary<string, ICrawledPropertyConfig>(crawledPropertyCategory3.Properties.ToDictionary((ICrawledPropertyConfig p) => p.Name));
				Guid currentPropSet = propset;
				foreach (CrawledProperty item in source.Where((CrawledProperty cp) => cp.Propset == currentPropSet))
				{
					if (!dictionary.ContainsKey(item.Name))
					{
						if (crawledPropertyCategory3.MapToContent != item.IsMappedToContents || crawledPropertyCategory3.AutoCreateManaged)
						{
							list2.Add(new CrawledPropertyConfig
							{
								Name = item.Name,
								NameEnum = item.IsNameEnum,
								MapToContents = item.IsMappedToContents
							});
						}
					}
					else
					{
						((CrawledPropertyConfig)dictionary[item.Name]).NameEnum = item.IsNameEnum;
					}
				}
				if (list2.Count > 0)
				{
					crawledPropertyCategory3.Properties = crawledPropertyCategory3.Properties.Concat(list2).ToArray();
				}
				if (value2.AutoCreateNewManagedProperties)
				{
					propSets.Add(propset.ToString(), crawledPropertyCategory3);
				}
				list.Add(crawledPropertyCategory3);
			}
		}
		return list;
	}

	private static IDictionary<int, IList<string>> CreateAliases(ManagedPropertyCollection managedProperties)
	{
		Dictionary<int, IList<string>> dictionary = new Dictionary<int, IList<string>>();
		foreach (Microsoft.Office.Server.Search.Administration.ManagedPropertyAlias alias in managedProperties.Aliases)
		{
			if (!dictionary.TryGetValue(alias.ManagedPropertyPID, out var value))
			{
				value = new List<string>();
				dictionary.Add(alias.ManagedPropertyPID, value);
			}
			value.Add(alias.Name);
		}
		return dictionary;
	}

	public static IndexSystemSchema CreateFastServerSchema(Schema schema, GetTenantModels getTenantModels)
	{
		ManagedPropertyCollection allManagedProperties = schema.AllManagedProperties;
		IDictionary<int, IList<string>> aliases = CreateAliases(allManagedProperties);
		IList<IIndexSystemField> fields = GetFields(allManagedProperties, "FSIndex", aliases);
		IDictionary<Guid, IDictionary<string, IList<ICrawledPropertyMapping>>> allMappings = GenerateMappingsCount(schema);
		Dictionary<Guid, IList<ICrawledPropertyConfig>> propertiesInCategories = BuildPropsetToCrawledPropertyMapping(schema, allMappings);
		Dictionary<string, ICrawledPropertyCategory> dictionary = new Dictionary<string, ICrawledPropertyCategory>();
		IList<ICrawledPropertyCategory> source = CreateCategories(schema, propertiesInCategories, dictionary);
		IndexSystemSchema indexSystemSchema = new IndexSystemSchema();
		indexSystemSchema.Fields = fields.ToArray();
		indexSystemSchema.CrawledPropertyCategories = source.ToArray();
		indexSystemSchema.Tenants = getTenantModels(schema.Database, dictionary, "FSIndex");
		return indexSystemSchema;
	}

	public static IndexSystemModel CreateModel(SearchIndexSystemInfo indexSystemInfo, IInternalSearchServiceApplication searchApplication, Func<Microsoft.Office.Server.Search.Administration.IRankingDatabase> createRankingDatabase, bool maintainSnapshots, bool pause, Schema schema)
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		IndexSystemModel indexSystemModel = new IndexSystemModel();
		indexSystemModel.Name = indexSystemInfo.IndexSystemName;
		indexSystemModel.Ordinal = indexSystemInfo.Ordinal;
		indexSystemModel.Paused = pause;
		indexSystemModel.MaintainSnapshots = maintainSnapshots;
		indexSystemModel.LastUpdated = schema.LastChangeTime.Ticks;
		IndexSystemModel indexSystemModel2 = indexSystemModel;
		if (indexSystemInfo.Type == IndexSystemIndexType.GraphServer)
		{
			indexSystemModel2.Schema = new IndexSystemSchema();
			AddGraphServerIndex(indexSystemModel2);
			return indexSystemModel2;
		}
		AddFastServerIndex(indexSystemModel2, searchApplication, indexSystemInfo);
		Microsoft.Office.Server.Search.Administration.IRankingDatabase rankingDatabase = createRankingDatabase();
		List<IRankingModel> list = new List<IRankingModel>(indexSystemModel2.RankingModels);
		list.AddRange(rankingDatabase.GetAllRankingModelsForCeres());
		indexSystemModel2.RankingModels = list.ToArray();
		return indexSystemModel2;
	}

	private static string FindPropertyName(int pid, ManagedPropertyCollection managedProperties)
	{
		IDictionary<int, ManagedProperty> managedPropertiesIdDictionary = managedProperties.managedPropertiesIdDictionary;
		if (!managedPropertiesIdDictionary.TryGetValue(pid, out var value))
		{
			return null;
		}
		return value.Name;
	}

	private static IndexSystemSortableType ConvertSortableType(ManagedProperty managedProperty)
	{
		if (!managedProperty.Sortable)
		{
			return IndexSystemSortableType.None;
		}
		if (managedProperty.SortableType == SortableType.Latent)
		{
			return IndexSystemSortableType.Latent;
		}
		return IndexSystemSortableType.Enabled;
	}

	internal static IndexSystemFieldType ConvertType(ManagedDataType omType)
	{
		return omType switch
		{
			ManagedDataType.Binary => IndexSystemFieldType.Binary, 
			ManagedDataType.DateTime => IndexSystemFieldType.DateTime, 
			ManagedDataType.Decimal => IndexSystemFieldType.Decimal, 
			ManagedDataType.Integer => IndexSystemFieldType.Integer, 
			ManagedDataType.Text => IndexSystemFieldType.String, 
			ManagedDataType.YesNo => IndexSystemFieldType.Boolean, 
			ManagedDataType.Double => IndexSystemFieldType.Double, 
			_ => IndexSystemFieldType.Unsupported, 
		};
	}

	private static IndexSystemRefinerConfig ConvertRefinerConfig(ManagedProperty property)
	{
		if (property == null || !property.Refinable)
		{
			return null;
		}
		RefinerConfiguration refinerConfiguration = property.RefinerConfiguration;
		IndexSystemRefinerConfig indexSystemRefinerConfig = new IndexSystemRefinerConfig();
		indexSystemRefinerConfig.CutoffMaxBuckets = refinerConfiguration.CutoffMaxBuckets;
		indexSystemRefinerConfig.Divisor = refinerConfiguration.Divisor;
		indexSystemRefinerConfig.Intervals = refinerConfiguration.Intervals;
		indexSystemRefinerConfig.Resolution = refinerConfiguration.Resolution;
		IndexSystemRefinerConfig indexSystemRefinerConfig2 = indexSystemRefinerConfig;
		switch (refinerConfiguration.Type)
		{
		case RefinerType.Deep:
			indexSystemRefinerConfig2.Type = IndexSystemRefinerType.Deep;
			break;
		case RefinerType.Latent:
			indexSystemRefinerConfig2.Type = IndexSystemRefinerType.Latent;
			break;
		case RefinerType.Shallow:
			indexSystemRefinerConfig2.Type = IndexSystemRefinerType.Shallow;
			break;
		}
		switch (refinerConfiguration.Anchoring)
		{
		case RefinerAnchoring.Auto:
			indexSystemRefinerConfig2.Anchoring = IndexSystemRefinerAnchoring.Auto;
			break;
		case RefinerAnchoring.None:
			indexSystemRefinerConfig2.Anchoring = IndexSystemRefinerAnchoring.None;
			break;
		case RefinerAnchoring.Complete:
			indexSystemRefinerConfig2.Anchoring = IndexSystemRefinerAnchoring.Complete;
			break;
		case RefinerAnchoring.Prefix:
			indexSystemRefinerConfig2.Anchoring = IndexSystemRefinerAnchoring.Prefix;
			break;
		case RefinerAnchoring.Suffix:
			indexSystemRefinerConfig2.Anchoring = IndexSystemRefinerAnchoring.Suffix;
			break;
		}
		return indexSystemRefinerConfig2;
	}
}
