using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Web.Script.Serialization;
using System.Web.UI;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Discovery.WebControls;

[DefaultProperty("Text")]
[ToolboxData("<{0}:DiscoverySourcesWebControl runat=server></{0}:DiscoverySourcesWebControl>")]
public class DiscoveryQueriesWebControl : DiscoveryWebControlBase
{
	[Serializable]
	internal class DisplaySourceInfo
	{
		public string Filter;

		public bool IsMailbox;

		public string Id;

		public DisplaySourceInfo(string id, string filter, bool isMailbox)
		{
			Id = id;
			Filter = filter;
			IsMailbox = isMailbox;
		}
	}

	private SavedSearch m_search;

	private HashSet<int> m_sourceIds;

	private Dictionary<Source, List<SourceInfo>> m_sourceInfos;

	private Guid sharePointSourceId = Guid.Empty;

	private Guid exchangeSourceId = Guid.Empty;

	private Dictionary<Source, List<SourceInfo>> m_friendlySourceInfos;

	private DiscoveryTypeOption discoveryType;

	public DiscoveryTypeOption DiscoveryType
	{
		get
		{
			return discoveryType;
		}
		set
		{
			discoveryType = value;
		}
	}

	private SavedSearch Search
	{
		get
		{
			if (m_search == null && base.ItemId != -1 && m_currentCase != null && !m_currentCase.TryGetSavedSearchById(base.ItemId, out m_search))
			{
				m_search = null;
			}
			return m_search;
		}
	}

	protected override SourceManagementType InitialSourceManagement
	{
		get
		{
			if (Search != null)
			{
				return Search.SourceManagement;
			}
			if (DiscoveryType == DiscoveryTypeOption.DlpType)
			{
				return SourceManagementType.SearchEverything;
			}
			return SourceManagementType.AllContent;
		}
	}

	protected override string InitialQuery => string.Empty;

	protected override List<int> InitialSelection
	{
		get
		{
			List<int> list = new List<int>();
			if (Search != null)
			{
				if (Search.SourceManagement == SourceManagementType.Source)
				{
					foreach (int sourceId in Search.SourceIds)
					{
						list.Add(sourceId);
					}
				}
				else if (Search.SourceManagement == SourceManagementType.SourceGroup)
				{
					foreach (int sourceGroupId in Search.SourceGroupIds)
					{
						list.Add(sourceGroupId);
					}
				}
				else if (Search.SourceManagement == SourceManagementType.SearchEverything && Search.SearchEverythingOptions != SearchEverythingOptions.None)
				{
					foreach (SearchEverythingOptions value in Enum.GetValues(typeof(SearchEverythingOptions)))
					{
						if (value != SearchEverythingOptions.None && Search.SearchEverythingOptions.HasFlag(value))
						{
							list.Add((int)value);
						}
					}
				}
			}
			return list;
		}
	}

	protected override double InitialTotalItemCount
	{
		get
		{
			if (Search != null)
			{
				return Search.ItemCount;
			}
			return double.MinValue;
		}
	}

	protected override double InitialTotalSizeCount
	{
		get
		{
			if (Search != null)
			{
				return Search.TotalSize;
			}
			return double.MinValue;
		}
	}

	protected override Guid SharePointSourceId
	{
		get
		{
			EnsureSourceInfoList();
			return sharePointSourceId;
		}
	}

	protected override Guid ExchangeSourceId
	{
		get
		{
			EnsureSourceInfoList();
			return exchangeSourceId;
		}
	}

	protected override string SharePointFilters => string.Empty;

	protected override string SharePointQuery => GenerateSharePointQueryFromSourceInfo(forDisplay: false);

	protected override string SharePointSourcesXml => GenerateSharePointQueryFromSourceInfo(forDisplay: true);

	protected override string ExchangeFilters => string.Empty;

	protected override string ExchangeQuery => BuildExchangeQuery(forDisplay: false);

	protected override string ExchangeQueryForDisplay => BuildExchangeQuery(forDisplay: true);

	protected override Uri ManageSourcesUrl => new Uri(SPUtility.GetWebLayoutsFolder(SPContext.Current.Web) + ((DiscoveryType == DiscoveryTypeOption.DlpType) ? "DlpManageQuerySources.aspx" : "ManageQuerySources.aspx"));

	protected override string ManageSourcesLink => SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryQueriesAddNewLink;", null, (uint)CultureInfo.CurrentUICulture.LCID);

	protected override string TooManySourcesErrorMessage => SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryQueriesTooManySourcesWarning;", null, (uint)CultureInfo.CurrentUICulture.LCID);

	protected override string TableCss => "discovery-query-table";

	protected override string ContainerCss => "queryPickerContainer";

	protected override string NoSourcesSelectedMessage => Utility.GetFormatedResxResourceString(SPContext.Current.Web, "$Resources:dlccore,EDiscoveryNoSourcesSelectedQueries;", ManageSourcesLink);

	protected override bool IncludePreservationStatus => false;

	protected override bool ShowSourceType => false;

	protected override string SourcesAdvancedSearchInfo
	{
		get
		{
			EnsureSourceInfoList();
			Dictionary<string, DisplaySourceInfo> dictionary = new Dictionary<string, DisplaySourceInfo>(m_friendlySourceInfos.Keys.Count);
			if (m_friendlySourceInfos.Count > 0)
			{
				foreach (Source key in m_friendlySourceInfos.Keys)
				{
					if (!dictionary.ContainsKey(key.ContainerId))
					{
						DisplaySourceInfo value = new DisplaySourceInfo(key.DisplayId, GetAdvancedQueryInfoForSource(key), key.IsMailbox);
						dictionary.Add(key.ContainerId, value);
					}
				}
			}
			else
			{
				if (IsSearchEverythingSelected(SearchEverythingOptions.Exchange))
				{
					DisplaySourceInfo displaySourceInfo = new DisplaySourceInfo(SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryExchangeSearchEverythingSourcePath;", null, (uint)CultureInfo.CurrentUICulture.LCID), string.Empty, isMailbox: true);
					dictionary.Add(displaySourceInfo.Id, displaySourceInfo);
				}
				if (IsSearchEverythingSelected(SearchEverythingOptions.Sharepoint))
				{
					DisplaySourceInfo displaySourceInfo2 = new DisplaySourceInfo(SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoverySharepointSearchEverythingSourcePath;", null, (uint)CultureInfo.CurrentUICulture.LCID), string.Empty, isMailbox: false);
					dictionary.Add(displaySourceInfo2.Id, displaySourceInfo2);
				}
			}
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			return javaScriptSerializer.Serialize(dictionary);
		}
	}

	protected override bool IncludeSource(Source source)
	{
		switch (base.SourceManagement)
		{
		case SourceManagementType.AllContent:
			return true;
		case SourceManagementType.Source:
			if (Page.IsPostBack)
			{
				return base.SelectedSources.Contains(source.ItemId);
			}
			return Search.SourceIds.Contains(source.ItemId);
		case SourceManagementType.SourceGroup:
			if (m_sourceIds == null)
			{
				IList<int> list = ((!Page.IsPostBack) ? Search.SourceGroupIds : base.SelectedSources);
				m_sourceIds = new HashSet<int>();
				foreach (int item in list)
				{
					if (!m_currentCase.TryGetSourceGroupById(item, out var sourceGroup))
					{
						continue;
					}
					foreach (Source source2 in sourceGroup.Sources)
					{
						m_sourceIds.Add(source2.ItemId);
					}
				}
			}
			return m_sourceIds.Contains(source.ItemId);
		default:
			return false;
		}
	}

	private void EnsureSourceInfoList()
	{
		if (m_sourceInfos == null || m_friendlySourceInfos == null)
		{
			m_sourceInfos = new Dictionary<Source, List<SourceInfo>>();
			m_friendlySourceInfos = new Dictionary<Source, List<SourceInfo>>();
			switch (base.SourceManagement)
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
		foreach (int selectedSource in base.SelectedSources)
		{
			switch ((SearchEverythingOptions)selectedSource)
			{
			case SearchEverythingOptions.Exchange:
				exchangeSourceId = DiscoveryHelper.GetExchangeFederationId();
				break;
			case SearchEverythingOptions.Sharepoint:
				sharePointSourceId = Source.LocalSharePointSourceGuid;
				break;
			}
		}
	}

	private bool IsSearchEverythingSelected(SearchEverythingOptions sourceOption)
	{
		bool result = false;
		if (base.SourceManagement == SourceManagementType.SearchEverything)
		{
			foreach (int selectedSource in base.SelectedSources)
			{
				if (selectedSource == (int)sourceOption)
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	private void EnsureSourceInfoListForAllContent()
	{
		foreach (SourceGroup sourceGroup in m_currentCase.SourceGroups)
		{
			foreach (Source source in sourceGroup.Sources)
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
				SourceInfo sourceInfo2 = new SourceInfo();
				if (source.IsLocation)
				{
					string sourceGroupProperties = (sourceInfo2.SourceGroupProperties = sourceGroup.SPPropertiesFilter);
					sourceInfo.SourceGroupProperties = sourceGroupProperties;
					sharePointSourceId = source.FederationId;
				}
				else
				{
					string sourceGroupProperties2 = (sourceInfo2.SourceGroupProperties = sourceGroup.ExPropertiesFilter);
					sourceInfo.SourceGroupProperties = sourceGroupProperties2;
					exchangeSourceId = source.FederationId;
				}
				string sourceFederationId = (sourceInfo2.SourceFederationId = source.FederationId.ToString());
				sourceInfo.SourceFederationId = sourceFederationId;
				sourceInfo.SourceId = source.ContainerId;
				sourceInfo2.SourceId = source.DisplayId;
				string sourceGroupId = (sourceInfo2.SourceGroupId = sourceGroup.ItemId.ToString(CultureInfo.InvariantCulture));
				sourceInfo.SourceGroupId = sourceGroupId;
				string sourceGroupKeywordQuery = (sourceInfo2.SourceGroupKeywordQuery = sourceGroup.Query);
				sourceInfo.SourceGroupKeywordQuery = sourceGroupKeywordQuery;
				if (!m_sourceInfos.ContainsKey(source))
				{
					m_sourceInfos[source] = new List<SourceInfo>();
				}
				if (!m_friendlySourceInfos.ContainsKey(source))
				{
					m_friendlySourceInfos[source] = new List<SourceInfo>();
				}
				m_sourceInfos[source].Add(sourceInfo);
				m_friendlySourceInfos[source].Add(sourceInfo2);
			}
		}
		foreach (Source source2 in m_currentCase.Sources)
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
				SourceInfo sourceInfo3 = new SourceInfo();
				SourceInfo sourceInfo4 = new SourceInfo();
				string sourceFederationId2 = (sourceInfo4.SourceFederationId = source2.FederationId.ToString());
				sourceInfo3.SourceFederationId = sourceFederationId2;
				sourceInfo3.SourceId = source2.ContainerId;
				sourceInfo4.SourceId = source2.DisplayId;
				string sourceGroupKeywordQuery2 = (sourceInfo4.SourceGroupKeywordQuery = string.Empty);
				sourceInfo3.SourceGroupKeywordQuery = sourceGroupKeywordQuery2;
				string sourceGroupId2 = (sourceInfo4.SourceGroupId = string.Empty);
				sourceInfo3.SourceGroupId = sourceGroupId2;
				string sourceGroupProperties3 = (sourceInfo4.SourceGroupProperties = string.Empty);
				sourceInfo3.SourceGroupProperties = sourceGroupProperties3;
				m_sourceInfos[source2] = new List<SourceInfo>();
				m_sourceInfos[source2].Add(sourceInfo3);
				m_friendlySourceInfos[source2] = new List<SourceInfo>();
				m_friendlySourceInfos[source2].Add(sourceInfo4);
			}
		}
	}

	private void EnsureSourceInfoListForSelectedSources()
	{
		foreach (int selectedSource in base.SelectedSources)
		{
			if (m_currentCase.TryGetSourceById(selectedSource, out var source))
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
				SourceInfo sourceInfo2 = new SourceInfo();
				sourceInfo.SourceId = source.ContainerId;
				sourceInfo2.SourceId = source.DisplayId;
				string sourceFederationId = (sourceInfo2.SourceFederationId = source.FederationId.ToString());
				sourceInfo.SourceFederationId = sourceFederationId;
				string sourceGroupKeywordQuery = (sourceInfo2.SourceGroupKeywordQuery = string.Empty);
				sourceInfo.SourceGroupKeywordQuery = sourceGroupKeywordQuery;
				string sourceGroupId = (sourceInfo2.SourceGroupId = string.Empty);
				sourceInfo.SourceGroupId = sourceGroupId;
				string sourceGroupProperties = (sourceInfo2.SourceGroupProperties = string.Empty);
				sourceInfo.SourceGroupProperties = sourceGroupProperties;
				m_sourceInfos[source] = new List<SourceInfo>();
				m_sourceInfos[source].Add(sourceInfo);
				m_friendlySourceInfos[source] = new List<SourceInfo>();
				m_friendlySourceInfos[source].Add(sourceInfo2);
			}
		}
	}

	private void EnsureSourceInfoListForSourceGroup()
	{
		foreach (SourceGroup sourceGroup in m_currentCase.SourceGroups)
		{
			if (!base.SelectedSources.Contains(sourceGroup.ItemId))
			{
				continue;
			}
			foreach (Source source in sourceGroup.Sources)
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
				SourceInfo sourceInfo2 = new SourceInfo();
				if (source.IsLocation)
				{
					sharePointSourceId = source.FederationId;
					string sourceGroupProperties = (sourceInfo2.SourceGroupProperties = sourceGroup.SPPropertiesFilter);
					sourceInfo.SourceGroupProperties = sourceGroupProperties;
				}
				else
				{
					exchangeSourceId = source.FederationId;
					string sourceGroupProperties2 = (sourceInfo2.SourceGroupProperties = sourceGroup.ExPropertiesFilter);
					sourceInfo.SourceGroupProperties = sourceGroupProperties2;
				}
				string sourceFederationId = (sourceInfo2.SourceFederationId = source.FederationId.ToString());
				sourceInfo.SourceFederationId = sourceFederationId;
				sourceInfo.SourceId = source.ContainerId;
				sourceInfo2.SourceId = source.DisplayId;
				string sourceGroupId = (sourceInfo2.SourceGroupId = sourceGroup.ItemId.ToString(CultureInfo.InvariantCulture));
				sourceInfo.SourceGroupId = sourceGroupId;
				string sourceGroupKeywordQuery = (sourceInfo2.SourceGroupKeywordQuery = sourceGroup.Query);
				sourceInfo.SourceGroupKeywordQuery = sourceGroupKeywordQuery;
				if (!m_sourceInfos.ContainsKey(source))
				{
					m_sourceInfos[source] = new List<SourceInfo>();
				}
				if (!m_friendlySourceInfos.ContainsKey(source))
				{
					m_friendlySourceInfos[source] = new List<SourceInfo>();
				}
				m_sourceInfos[source].Add(sourceInfo);
				m_friendlySourceInfos[source].Add(sourceInfo2);
			}
		}
	}

	protected override string SourceQuery(Source source)
	{
		EnsureSourceInfoList();
		Sources sources = new Sources();
		sources.SourceType = ((!source.IsLocation) ? SourceTypes.Exchange : SourceTypes.SharePoint);
		if (m_sourceInfos.ContainsKey(source))
		{
			foreach (SourceInfo item in m_sourceInfos[source])
			{
				sources.AddSource(item);
			}
		}
		if (source.IsLocation)
		{
			DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(null, null, null, sources.ToXml());
			return discoverySearchKQLQueryBuilder.GetDiscoverySearchKQLQuery();
		}
		return sources.ToXml();
	}

	private string GenerateSharePointQueryFromSourceInfo(bool forDisplay)
	{
		EnsureSourceInfoList();
		Sources sources = new Sources();
		sources.SourceType = SourceTypes.SharePoint;
		bool flag = IsSearchEverythingSelected(SearchEverythingOptions.Sharepoint);
		if (flag)
		{
			sources.SourceFederationId = SharePointSourceId.ToString();
			sources.SearchEverything = true;
			if (forDisplay)
			{
				SourceInfo sourceInfo = new SourceInfo();
				sourceInfo.SourceId = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoverySharepointSearchEverythingSourcePath;", null, (uint)CultureInfo.CurrentUICulture.LCID);
				sourceInfo.SourceFederationId = sources.SourceFederationId;
				sourceInfo.SourceGroupKeywordQuery = string.Empty;
				sourceInfo.SourceGroupId = string.Empty;
				sourceInfo.SourceGroupProperties = string.Empty;
				sources.AddSource(sourceInfo);
			}
		}
		else
		{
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
		}
		if (sources.SourceList.Count > 0 || flag)
		{
			if (forDisplay)
			{
				return sources.ToXml();
			}
			DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(null, null, null, sources.ToXml());
			return discoverySearchKQLQueryBuilder.GetDiscoverySearchKQLQuery();
		}
		return string.Empty;
	}

	private string BuildExchangeQuery(bool forDisplay)
	{
		EnsureSourceInfoList();
		Sources sources = new Sources();
		sources.SourceType = SourceTypes.Exchange;
		bool flag = IsSearchEverythingSelected(SearchEverythingOptions.Exchange);
		if (flag)
		{
			sources.SourceFederationId = ExchangeSourceId.ToString();
			sources.SearchEverything = true;
			if (forDisplay)
			{
				SourceInfo sourceInfo = new SourceInfo();
				sourceInfo.SourceId = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryExchangeSearchEverythingSourcePath;", null, (uint)CultureInfo.CurrentUICulture.LCID);
				sourceInfo.SourceFederationId = sources.SourceFederationId;
				sourceInfo.SourceGroupKeywordQuery = string.Empty;
				sourceInfo.SourceGroupId = string.Empty;
				sourceInfo.SourceGroupProperties = string.Empty;
				sources.AddSource(sourceInfo);
			}
		}
		else
		{
			Dictionary<Source, List<SourceInfo>> dictionary = (forDisplay ? m_friendlySourceInfos : m_sourceInfos);
			foreach (Source key in dictionary.Keys)
			{
				if (!key.IsMailbox)
				{
					continue;
				}
				foreach (SourceInfo item in dictionary[key])
				{
					sources.AddSource(item);
				}
			}
		}
		if (sources.SourceList.Count > 0 || (flag && ExchangeSourceId != Guid.Empty))
		{
			return sources.ToXml();
		}
		return string.Empty;
	}

	private string GetAdvancedQueryInfoForSource(Source source)
	{
		Sources sources = new Sources();
		foreach (SourceInfo item in m_friendlySourceInfos[source])
		{
			sources.AddSource(item);
		}
		DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(string.Empty, null, null, sources.ToXml());
		return discoverySearchKQLQueryBuilder.GetDiscoverySearchKQLQuery(excludePathRestriction: true);
	}
}
