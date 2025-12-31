using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Web.UI;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Discovery.WebControls;

[DefaultProperty("Text")]
[ToolboxData("<{0}:DiscoverySourcesWebControl runat=server></{0}:DiscoverySourcesWebControl>")]
public class DiscoverySourcesWebControl : DiscoveryWebControlBase
{
	private SourceGroup m_group;

	private Guid sharePointSourceId = Guid.Empty;

	private Guid exchangeSourceId = Guid.Empty;

	private bool sharePointSourceIdLoaded;

	private bool exchangeSourceIdLoaded;

	private SourceGroup Group
	{
		get
		{
			if (m_group == null && base.ItemId != -1 && m_currentCase != null && !m_currentCase.TryGetSourceGroupById(base.ItemId, out m_group))
			{
				m_group = null;
			}
			return m_group;
		}
	}

	protected override Guid SharePointSourceId
	{
		get
		{
			if (!sharePointSourceIdLoaded)
			{
				Case current = Case.Current;
				foreach (int selectedSource in base.SelectedSources)
				{
					if (current.TryGetSourceById(selectedSource, out var source) && source.IsLocation)
					{
						sharePointSourceId = source.FederationId;
						sharePointSourceIdLoaded = true;
						break;
					}
				}
			}
			return sharePointSourceId;
		}
	}

	protected override string SharePointFilters
	{
		get
		{
			if (m_group != null)
			{
				return m_group.SPPropertiesFilter;
			}
			return string.Empty;
		}
	}

	protected override string SharePointQuery
	{
		get
		{
			Case current = Case.Current;
			Sources sources = new Sources();
			sources.SourceType = SourceTypes.SharePoint;
			foreach (int selectedSource in base.SelectedSources)
			{
				if (current.TryGetSourceById(selectedSource, out var source) && source.IsLocation)
				{
					sharePointSourceId = source.FederationId;
					SourceInfo sourceInfo = new SourceInfo();
					sourceInfo.SourceId = source.ContainerId;
					sourceInfo.SourceFederationId = source.FederationId.ToString();
					sourceInfo.SourceGroupKeywordQuery = string.Empty;
					sourceInfo.SourceGroupId = string.Empty;
					sourceInfo.SourceGroupProperties = string.Empty;
					sources.AddSource(sourceInfo);
				}
			}
			sharePointSourceIdLoaded = true;
			if (sources.SourceList.Count > 0)
			{
				DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(null, null, null, sources.ToXml());
				return discoverySearchKQLQueryBuilder.GetDiscoverySearchKQLQuery();
			}
			return string.Empty;
		}
	}

	protected override Guid ExchangeSourceId
	{
		get
		{
			if (!exchangeSourceIdLoaded)
			{
				Case current = Case.Current;
				foreach (int selectedSource in base.SelectedSources)
				{
					if (current.TryGetSourceById(selectedSource, out var source) && source.IsLocation)
					{
						exchangeSourceId = source.FederationId;
						exchangeSourceIdLoaded = true;
						break;
					}
				}
			}
			return exchangeSourceId;
		}
	}

	protected override string ExchangeFilters
	{
		get
		{
			if (m_group != null)
			{
				return m_group.ExPropertiesFilter;
			}
			return string.Empty;
		}
	}

	protected override string ExchangeQuery
	{
		get
		{
			Case current = Case.Current;
			Sources sources = new Sources();
			sources.SourceType = SourceTypes.Exchange;
			foreach (int selectedSource in base.SelectedSources)
			{
				if (current.TryGetSourceById(selectedSource, out var source) && source.IsMailbox)
				{
					exchangeSourceId = source.FederationId;
					SourceInfo sourceInfo = new SourceInfo();
					sourceInfo.SourceId = source.ContainerId;
					sourceInfo.SourceFederationId = source.FederationId.ToString();
					sourceInfo.SourceGroupKeywordQuery = string.Empty;
					sourceInfo.SourceGroupId = string.Empty;
					sourceInfo.SourceGroupProperties = string.Empty;
					sources.AddSource(sourceInfo);
				}
			}
			exchangeSourceIdLoaded = true;
			if (sources.SourceList.Count > 0)
			{
				return sources.ToXml();
			}
			return string.Empty;
		}
	}

	protected override string InitialQuery
	{
		get
		{
			if (m_group != null)
			{
				return m_group.Query;
			}
			return string.Empty;
		}
	}

	protected override double InitialTotalItemCount
	{
		get
		{
			if (Group != null)
			{
				return Group.Items;
			}
			return double.MinValue;
		}
	}

	protected override double InitialTotalSizeCount
	{
		get
		{
			if (Group != null)
			{
				return Group.Size;
			}
			return double.MinValue;
		}
	}

	protected override SourceManagementType InitialSourceManagement => SourceManagementType.Source;

	protected override List<int> InitialSelection
	{
		get
		{
			List<int> list = new List<int>();
			if (Group != null && Group.Sources != null)
			{
				foreach (Source source in Group.Sources)
				{
					list.Add(source.ItemId);
				}
			}
			return list;
		}
	}

	protected override Uri ManageSourcesUrl => new Uri(SPUtility.GetWebLayoutsFolder(SPContext.Current.Web) + "AddSources.aspx");

	protected override string ManageSourcesLink => SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryAddNewLink;", null, (uint)CultureInfo.CurrentUICulture.LCID);

	protected override string TooManySourcesErrorMessage => SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCollectionsTooManySourcesWarning;", null, (uint)CultureInfo.CurrentUICulture.LCID);

	protected override string TableCss => "discovery-source-table";

	protected override string ContainerCss => "sourcePickerContainer";

	protected override string NoSourcesSelectedMessage => Utility.GetFormatedResxResourceString(SPContext.Current.Web, "$Resources:dlccore,EDiscoveryNoSourcesSelected;", ManageSourcesLink);

	protected override bool IncludePreservationStatus => true;

	protected override bool ShowSourceType => true;

	protected override bool IncludeSource(Source source)
	{
		if (Page.IsPostBack)
		{
			return base.SelectedSources.Contains(source.ItemId);
		}
		if (Group != null)
		{
			return Group.ContainsSourceId(source.ItemId);
		}
		return false;
	}

	protected override string SourceQuery(Source source)
	{
		Sources sources = new Sources();
		sources.SourceType = ((!source.IsLocation) ? SourceTypes.Exchange : SourceTypes.SharePoint);
		SourceInfo sourceInfo = new SourceInfo();
		sourceInfo.SourceId = source.ContainerId;
		sourceInfo.SourceFederationId = source.FederationId.ToString();
		sourceInfo.SourceGroupKeywordQuery = string.Empty;
		sourceInfo.SourceGroupId = string.Empty;
		sourceInfo.SourceGroupProperties = string.Empty;
		sources.AddSource(sourceInfo);
		if (source.IsLocation)
		{
			DiscoverySearchKQLQueryBuilder discoverySearchKQLQueryBuilder = new DiscoverySearchKQLQueryBuilder(null, null, null, sources.ToXml());
			return discoverySearchKQLQueryBuilder.GetDiscoverySearchKQLQuery();
		}
		return sources.ToXml();
	}
}
