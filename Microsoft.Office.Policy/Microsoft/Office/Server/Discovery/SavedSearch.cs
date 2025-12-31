using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.ServiceModel;
using System.Web.Script.Serialization;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Discovery.Internal;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Discovery;

public class SavedSearch
{
	private const bool SharePointTrimDuplicates = false;

	private Case parentCase;

	private SPListItem listItem;

	private Dictionary<Source, List<SourceInfo>> m_sourceInfos;

	private Guid sharePointSourceId = Guid.Empty;

	private Guid exchangeSourceId = Guid.Empty;

	private List<int> sourceIds;

	private List<int> sourceGroupIds;

	public string CanonicalId => DiscoveryObjectFactory.CreateObjectId(this);

	internal static SavedSearch Current
	{
		get
		{
			SPListItem sPListItem = SPContext.Current.ListItem;
			if (sPListItem != null)
			{
				return new SavedSearch(sPListItem);
			}
			return Case.Current.CreateSavedSearch();
		}
	}

	public string Name
	{
		get
		{
			return (string)listItem[DlcFieldIds.EDiscoveryName];
		}
		set
		{
			listItem[DlcFieldIds.EDiscoveryName] = value;
			listItem[SPBuiltInFieldId.Title] = value;
		}
	}

	public bool Deduplication
	{
		get
		{
			if (listItem[DlcFieldIds.EDiscoveryDeduplication] != null)
			{
				return (bool)listItem[DlcFieldIds.EDiscoveryDeduplication];
			}
			return false;
		}
		set
		{
			listItem[DlcFieldIds.EDiscoveryDeduplication] = value;
		}
	}

	internal bool Stemming
	{
		get
		{
			return false;
		}
		set
		{
			listItem[DlcFieldIds.EDiscoveryStemming] = value;
		}
	}

	internal List<PickerEntity> AuthorFilter
	{
		get
		{
			return DiscoveryHelper.GetAuthorFilter(listItem, ParentCase.CaseWeb);
		}
		set
		{
			DiscoveryHelper.SetAuthorFilter(listItem, ParentCase.CaseWeb, value);
		}
	}

	public DateTime DateStartFilter
	{
		get
		{
			if (listItem[DlcFieldIds.EDiscoveryStartDateId] == null)
			{
				return DateTime.MinValue;
			}
			return (DateTime)listItem[DlcFieldIds.EDiscoveryStartDateId];
		}
		set
		{
			if (value == DateTime.MinValue)
			{
				listItem[DlcFieldIds.EDiscoveryStartDateId] = null;
			}
			else
			{
				listItem[DlcFieldIds.EDiscoveryStartDateId] = value;
			}
		}
	}

	public DateTime DateEndFilter
	{
		get
		{
			if (listItem[DlcFieldIds.EDiscoveryEndDateId] == null)
			{
				return DateTime.MinValue;
			}
			return (DateTime)listItem[DlcFieldIds.EDiscoveryEndDateId];
		}
		set
		{
			if (value == DateTime.MinValue)
			{
				listItem[DlcFieldIds.EDiscoveryEndDateId] = null;
			}
			else
			{
				listItem[DlcFieldIds.EDiscoveryEndDateId] = value;
			}
		}
	}

	public string SPRefinements
	{
		get
		{
			return (string)listItem[DlcFieldIds.EDiscoverySPRefinersId];
		}
		set
		{
			listItem[DlcFieldIds.EDiscoverySPRefinersId] = value;
		}
	}

	public string EXRefinements
	{
		get
		{
			return (string)listItem[DlcFieldIds.EDiscoveryEXRefinersId];
		}
		set
		{
			listItem[DlcFieldIds.EDiscoveryEXRefinersId] = value;
		}
	}

	public string SPFilters => DiscoveryHelper.BuildSPFilter(AuthorFilter, DateEndFilter, ParentCase.CaseWeb.Locale);

	public string EXFilters => DiscoveryHelper.BuildExFilter(AuthorFilter, DateStartFilter, DateEndFilter, string.Empty, ParentCase.CaseWeb.Locale);

	public IList<int> SourceIds
	{
		get
		{
			if (sourceIds == null)
			{
				List<int> list = new List<int>();
				if (listItem[DlcFieldIds.EDiscoverySourceLookup] is SPFieldLookupValueCollection sPFieldLookupValueCollection)
				{
					foreach (SPFieldLookupValue item in sPFieldLookupValueCollection)
					{
						list.Add(item.LookupId);
					}
				}
				sourceIds = list;
			}
			return sourceIds;
		}
	}

	public IList<int> SourceGroupIds
	{
		get
		{
			if (sourceGroupIds == null)
			{
				List<int> list = new List<int>();
				if (listItem[DlcFieldIds.EDiscoverySourceGroupLookup] is SPFieldLookupValueCollection sPFieldLookupValueCollection)
				{
					foreach (SPFieldLookupValue item in sPFieldLookupValueCollection)
					{
						list.Add(item.LookupId);
					}
				}
				sourceGroupIds = list;
			}
			return sourceGroupIds;
		}
	}

	public SearchEverythingOptions SearchEverythingOptions
	{
		get
		{
			bool flag = DiscoveryHelper.IsFlightedFeatureEnabled(DiscoveryHelper.FlightedFeatures.EnableSearchEverything);
			if (listItem[DlcFieldIds.EDiscoverySearchEverythingOptions] == null || !flag)
			{
				return SearchEverythingOptions.None;
			}
			return (SearchEverythingOptions)listItem[DlcFieldIds.EDiscoverySearchEverythingOptions];
		}
		set
		{
			listItem[DlcFieldIds.EDiscoverySearchEverythingOptions] = (int)value;
		}
	}

	public string Query
	{
		get
		{
			return (string)listItem[DlcFieldIds.EDiscoveryQuery];
		}
		set
		{
			listItem[DlcFieldIds.EDiscoveryQuery] = value;
		}
	}

	internal SPListItem Item => listItem;

	internal int ItemId => listItem.ID;

	internal Case ParentCase
	{
		get
		{
			if (parentCase == null)
			{
				parentCase = new Case(listItem.Web);
			}
			return parentCase;
		}
	}

	public double ItemCount
	{
		get
		{
			if (listItem[DlcFieldIds.EDiscoveryItems] != null)
			{
				return (double)listItem[DlcFieldIds.EDiscoveryItems];
			}
			return 0.0;
		}
		set
		{
			listItem[DlcFieldIds.EDiscoveryItems] = value;
		}
	}

	public SourceManagementType SourceManagement
	{
		get
		{
			SourceManagementType sourceManagementType = SourceManagementType.AllContent;
			if (!string.IsNullOrEmpty((string)listItem[DlcFieldIds.EDiscoverySourceManagement]))
			{
				sourceManagementType = (SourceManagementType)Enum.Parse(typeof(SourceManagementType), (string)listItem[DlcFieldIds.EDiscoverySourceManagement]);
			}
			if (sourceManagementType == SourceManagementType.SearchEverything && !DiscoveryHelper.IsFlightedFeatureEnabled(DiscoveryHelper.FlightedFeatures.EnableSearchEverything))
			{
				sourceManagementType = SourceManagementType.AllContent;
			}
			return sourceManagementType;
		}
		set
		{
			listItem[DlcFieldIds.EDiscoverySourceManagement] = value.ToString();
		}
	}

	public double TotalSize
	{
		get
		{
			if (listItem[DlcFieldIds.EDiscoverySize] != null)
			{
				return (double)listItem[DlcFieldIds.EDiscoverySize];
			}
			return 0.0;
		}
		set
		{
			listItem[DlcFieldIds.EDiscoverySize] = value;
		}
	}

	internal string SharePointQuery
	{
		get
		{
			EnsureSourceInfoList();
			Sources sources = new Sources();
			sources.SourceType = SourceTypes.SharePoint;
			bool flag = SearchEverythingOptions.HasFlag(SearchEverythingOptions.Sharepoint);
			if (flag)
			{
				sources.SourceFederationId = SharePointSourceId.ToString();
				sources.SearchEverything = true;
			}
			foreach (Source key in m_sourceInfos.Keys)
			{
				if (!key.IsLocation)
				{
					continue;
				}
				foreach (SourceInfo item in m_sourceInfos[key])
				{
					sources.AddSource(item);
				}
			}
			if (sources.SourceList.Count > 0 || flag)
			{
				List<string> refiners = new List<string>();
				List<string> properties = new List<string>();
				DiscoveryHelper.AppendToRefinersList(SPRefinements, ref refiners, useDisplayValue: true);
				DiscoveryHelper.AppendToPropertiesList(SPFilters, ref properties);
				DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(Query, properties, refiners, sources.ToXml());
				return discoverySearchKQLQueryBuilder.GetDiscoverySearchKQLQuery();
			}
			return string.Empty;
		}
	}

	internal string ExchangeQuery => Query;

	internal string ExchangeSources
	{
		get
		{
			EnsureSourceInfoList();
			Sources sources = new Sources();
			sources.SourceType = SourceTypes.Exchange;
			bool flag = SearchEverythingOptions.HasFlag(SearchEverythingOptions.Exchange);
			if (flag)
			{
				sources.SourceFederationId = ExchangeSourceId.ToString();
				sources.SearchEverything = true;
			}
			foreach (Source key in m_sourceInfos.Keys)
			{
				if (!key.IsMailbox)
				{
					continue;
				}
				foreach (SourceInfo item in m_sourceInfos[key])
				{
					sources.AddSource(item);
				}
			}
			if (sources.SourceList.Count > 0 || flag)
			{
				return sources.ToXml();
			}
			return string.Empty;
		}
	}

	internal Guid SharePointSourceId
	{
		get
		{
			EnsureSourceInfoList();
			return sharePointSourceId;
		}
	}

	internal Guid ExchangeSourceId
	{
		get
		{
			EnsureSourceInfoList();
			return exchangeSourceId;
		}
	}

	internal event EventHandler<EventArgs> Created;

	internal event EventHandler<EventArgs> Deleting;

	public SavedSearch(SPListItem listItem)
	{
		this.listItem = listItem;
	}

	internal void RemoveSource(Source source)
	{
		if (source == null)
		{
			throw new ArgumentNullException("source");
		}
		if (SourceManagement != SourceManagementType.Source)
		{
			throw new InvalidOperationException("SavedSearch must have Source as SourceManagement type");
		}
		SourceIds.Remove(source.ItemId);
	}

	internal void AddSource(Source source)
	{
		if (source == null)
		{
			throw new ArgumentNullException("source");
		}
		if (SourceManagement != SourceManagementType.Source)
		{
			throw new InvalidOperationException("SavedSearch must have Source as SourceManagement type");
		}
		SourceIds.Add(source.ItemId);
	}

	internal void RemoveSourceGroup(SourceGroup sourceGroup)
	{
		if (sourceGroup == null)
		{
			throw new ArgumentNullException("sourceGroup");
		}
		if (SourceManagement != SourceManagementType.SourceGroup)
		{
			throw new InvalidOperationException("SavedSearch must be have SourceGroup as SourceManagement type");
		}
		SourceGroupIds.Remove(sourceGroup.ItemId);
	}

	internal void AddSourceGroup(SourceGroup sourceGroup)
	{
		if (sourceGroup == null)
		{
			throw new ArgumentNullException("sourceGroup");
		}
		if (SourceManagement != SourceManagementType.SourceGroup)
		{
			throw new InvalidOperationException("SavedSearch must be have SourceGroup as SourceManagement type");
		}
		SourceGroupIds.Add(sourceGroup.ItemId);
	}

	public void Update()
	{
		if (sourceIds != null)
		{
			SPFieldLookupValueCollection sPFieldLookupValueCollection = new SPFieldLookupValueCollection();
			foreach (int sourceId in sourceIds)
			{
				sPFieldLookupValueCollection.Add(new SPFieldLookupValue(sourceId, ""));
			}
			listItem[DlcFieldIds.EDiscoverySourceLookup] = sPFieldLookupValueCollection;
		}
		if (sourceGroupIds != null)
		{
			SPFieldLookupValueCollection sPFieldLookupValueCollection2 = new SPFieldLookupValueCollection();
			foreach (int sourceGroupId in sourceGroupIds)
			{
				sPFieldLookupValueCollection2.Add(new SPFieldLookupValue(sourceGroupId, ""));
			}
			listItem[DlcFieldIds.EDiscoverySourceGroupLookup] = sPFieldLookupValueCollection2;
		}
		bool flag = false;
		if (listItem.ID == 0)
		{
			flag = true;
		}
		listItem.Update();
		if (flag && this.Created != null)
		{
			this.Created(this, new EventArgs());
		}
	}

	public void Delete()
	{
		if (this.Deleting != null)
		{
			this.Deleting(this, new EventArgs());
		}
		listItem.Delete();
	}

	public void UpdateStatistics()
	{
		KeywordQuery keywordQuery = null;
		KeywordQuery keywordQuery2 = null;
		Dictionary<string, ResultTableCollection> resultDictionary = null;
		Dictionary<string, Query> dictionary = new Dictionary<string, Query>();
		try
		{
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			if (!SharePointSourceId.Equals(Guid.Empty))
			{
				keywordQuery = new KeywordQuery(SPContext.Current.Site);
				keywordQuery.QueryText = SharePointQuery;
				keywordQuery.RowLimit = 1;
				keywordQuery.Refiners = "Size";
				keywordQuery.SourceId = SharePointSourceId;
				keywordQuery.EnableStemming = Stemming;
				keywordQuery.TrimDuplicates = false;
				DiscoveryHelper.PopulateDiscoveryQueryDefaults(keywordQuery);
				dictionary.Add(keywordQuery.SourceId.ToString(), keywordQuery);
			}
			if (!ExchangeSourceId.Equals(Guid.Empty))
			{
				keywordQuery2 = new KeywordQuery(SPContext.Current.Site);
				keywordQuery2.QueryText = ExchangeQuery;
				if (!string.IsNullOrEmpty(EXRefinements))
				{
					List<RefinementCategory> list = javaScriptSerializer.Deserialize<List<RefinementCategory>>(EXRefinements);
					foreach (RefinementCategory item in list)
					{
						keywordQuery2.RefinementFilters.Add(DiscoveryHelper.propertyConverter.Replace(item.ToString(), ":$1"));
					}
				}
				if (!string.IsNullOrEmpty(EXFilters))
				{
					keywordQuery2.Properties["Discovery_Properties"] = EXFilters;
				}
				keywordQuery2.RowLimit = 1;
				keywordQuery2.SourceId = ExchangeSourceId;
				keywordQuery2.Properties["Discovery_Sources"] = ExchangeSources;
				keywordQuery2.EnableStemming = Stemming;
				keywordQuery2.TrimDuplicates = Deduplication;
				DiscoveryHelper.PopulateDiscoveryQueryDefaults(keywordQuery2);
				Utility.SetExchangeSettings(keywordQuery2);
				dictionary.Add(keywordQuery2.SourceId.ToString(), keywordQuery2);
			}
			resultDictionary = ExecuteSearchQueries(dictionary, handleExceptions: false);
		}
		catch (CommunicationException)
		{
		}
		finally
		{
			keywordQuery?.Dispose();
			keywordQuery2?.Dispose();
		}
		DiscoveryHelper.GetStatisticsFromResultsCollection(resultDictionary, SharePointSourceId, ExchangeSourceId, out var count, out var size);
		ItemCount = count;
		TotalSize = (double)size / 1048576.0;
		Update();
	}

	private static Dictionary<string, ResultTableCollection> ExecuteSearchQueries(Dictionary<string, Query> queries, bool handleExceptions)
	{
		SearchExecutor searchExecutor = new SearchExecutor();
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			return searchExecutor.ExecuteQueries(queries, handleExceptions);
		}
		return searchExecutor.ExecuteQueries_Client(queries.Keys.ToArray(), queries.Values.ToArray(), handleExceptions);
	}

	public SavedSearch Copy()
	{
		SavedSearch savedSearch = ParentCase.CreateSavedSearch();
		savedSearch.Query = Query;
		savedSearch.Name = GetUniqueCopyName();
		savedSearch.TotalSize = TotalSize;
		savedSearch.ItemCount = ItemCount;
		savedSearch.listItem[DlcFieldIds.EDiscoverySourceLookup] = listItem[DlcFieldIds.EDiscoverySourceLookup];
		savedSearch.SourceManagement = SourceManagement;
		savedSearch.listItem[DlcFieldIds.EDiscoverySourceGroupLookup] = listItem[DlcFieldIds.EDiscoverySourceGroupLookup];
		savedSearch.DateStartFilter = DateStartFilter;
		savedSearch.DateEndFilter = DateEndFilter;
		savedSearch.AuthorFilter = AuthorFilter;
		savedSearch.Stemming = Stemming;
		savedSearch.Deduplication = Deduplication;
		savedSearch.SPRefinements = SPRefinements;
		savedSearch.EXRefinements = EXRefinements;
		savedSearch.Update();
		return savedSearch;
	}

	private string GetUniqueCopyName()
	{
		string formatedResxResourceString = Utility.GetFormatedResxResourceString(ParentCase.CaseWeb, "$Resources:dlccore,EDiscoverySavedSearchCopyName;", Name);
		int num = 1;
		while (ParentCase.NameExists(formatedResxResourceString))
		{
			formatedResxResourceString = Utility.GetFormatedResxResourceString(ParentCase.CaseWeb, "$Resources:dlccore,EDiscoverySavedSearchCopyNameUnique;", Name, num.ToString(CultureInfo.CurrentCulture));
			num++;
		}
		return formatedResxResourceString;
	}

	private void EnsureSourceInfoList()
	{
		if (m_sourceInfos == null)
		{
			m_sourceInfos = new Dictionary<Source, List<SourceInfo>>();
			switch (SourceManagement)
			{
			case SourceManagementType.AllContent:
				EnsureSourceInfoListForAllContent();
				break;
			case SourceManagementType.Source:
				EnsureSourceInfoListForSelectedSources();
				break;
			case SourceManagementType.SourceGroup:
				EnsureSourceInfoListForSourceGroup();
				break;
			case SourceManagementType.SearchEverything:
				EnsureSourceIdForSearchEverything();
				break;
			}
		}
	}

	private void EnsureSourceIdForSearchEverything()
	{
		if (SearchEverythingOptions.HasFlag(SearchEverythingOptions.Exchange))
		{
			exchangeSourceId = DiscoveryHelper.GetExchangeFederationId();
		}
		if (SearchEverythingOptions.HasFlag(SearchEverythingOptions.Sharepoint))
		{
			sharePointSourceId = Source.LocalSharePointSourceGuid;
		}
	}

	private void EnsureSourceInfoListForSourceGroup()
	{
		foreach (SourceGroup sourceGroup in ParentCase.SourceGroups)
		{
			if (!SourceGroupIds.Contains(sourceGroup.ItemId))
			{
				continue;
			}
			foreach (Source source in sourceGroup.Sources)
			{
				SourceInfo sourceInfo = new SourceInfo();
				if (source.IsLocation)
				{
					sourceInfo.SourceGroupProperties = sourceGroup.SPPropertiesFilter;
					sharePointSourceId = source.FederationId;
				}
				else
				{
					sourceInfo.SourceGroupProperties = sourceGroup.ExPropertiesFilter;
					exchangeSourceId = source.FederationId;
				}
				sourceInfo.SourceFederationId = source.FederationId.ToString();
				sourceInfo.SourceId = source.ContainerId;
				sourceInfo.SourceGroupId = sourceGroup.ItemId.ToString(CultureInfo.InvariantCulture);
				sourceInfo.SourceGroupKeywordQuery = sourceGroup.Query;
				if (!m_sourceInfos.ContainsKey(source))
				{
					m_sourceInfos[source] = new List<SourceInfo>();
				}
				m_sourceInfos[source].Add(sourceInfo);
			}
		}
	}

	private void EnsureSourceInfoListForSelectedSources()
	{
		foreach (int sourceId in SourceIds)
		{
			if (ParentCase.TryGetSourceById(sourceId, out var source))
			{
				if (source.IsLocation)
				{
					sharePointSourceId = source.FederationId;
				}
				else
				{
					exchangeSourceId = source.FederationId;
				}
				SourceInfo sourceInfo = new SourceInfo();
				sourceInfo.SourceId = source.ContainerId;
				sourceInfo.SourceFederationId = source.FederationId.ToString();
				sourceInfo.SourceGroupKeywordQuery = string.Empty;
				sourceInfo.SourceGroupId = string.Empty;
				sourceInfo.SourceGroupProperties = string.Empty;
				m_sourceInfos[source] = new List<SourceInfo>();
				m_sourceInfos[source].Add(sourceInfo);
			}
		}
	}

	private void EnsureSourceInfoListForAllContent()
	{
		foreach (SourceGroup sourceGroup in ParentCase.SourceGroups)
		{
			foreach (Source source in sourceGroup.Sources)
			{
				SourceInfo sourceInfo = new SourceInfo();
				if (source.IsLocation)
				{
					sharePointSourceId = source.FederationId;
					sourceInfo.SourceGroupProperties = sourceGroup.SPPropertiesFilter;
				}
				else
				{
					exchangeSourceId = source.FederationId;
					sourceInfo.SourceGroupProperties = sourceGroup.ExPropertiesFilter;
				}
				sourceInfo.SourceFederationId = source.FederationId.ToString();
				sourceInfo.SourceId = source.ContainerId;
				sourceInfo.SourceGroupId = sourceGroup.ItemId.ToString(CultureInfo.InvariantCulture);
				sourceInfo.SourceGroupKeywordQuery = sourceGroup.Query;
				if (!m_sourceInfos.ContainsKey(source))
				{
					m_sourceInfos[source] = new List<SourceInfo>();
				}
				m_sourceInfos[source].Add(sourceInfo);
			}
		}
		foreach (Source source2 in ParentCase.Sources)
		{
			if (!m_sourceInfos.ContainsKey(source2))
			{
				if (source2.IsLocation)
				{
					sharePointSourceId = source2.FederationId;
				}
				else
				{
					exchangeSourceId = source2.FederationId;
				}
				SourceInfo sourceInfo2 = new SourceInfo();
				sourceInfo2.SourceFederationId = source2.FederationId.ToString();
				sourceInfo2.SourceId = source2.ContainerId;
				sourceInfo2.SourceGroupKeywordQuery = string.Empty;
				sourceInfo2.SourceGroupId = string.Empty;
				sourceInfo2.SourceGroupProperties = string.Empty;
				m_sourceInfos[source2] = new List<SourceInfo>();
				m_sourceInfos[source2].Add(sourceInfo2);
			}
		}
	}
}
