using System;
using System.Collections.Generic;
using System.Data;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Office.Server.Search.Administration.Topology;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchServiceApplicationAccessor : Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor
{
	private readonly Guid ssaId;

	public Microsoft.Office.Server.Search.Administration.SearchApi SearchApi => Ssa.SearchApi;

	public Microsoft.Office.Server.Search.Administration.SearchApi SettingsSearchApi => Ssa.SettingsSearchApi;

	public string ApplicationName => Ssa.ApplicationName;

	public bool QueryGraph
	{
		get
		{
			return Ssa.QueryGraph;
		}
		set
		{
			Ssa.QueryGraph = value;
		}
	}

	public ISearchTopology ActiveTopology => Ssa.ActiveTopology;

	public List<Microsoft.Office.Server.Search.Administration.SearchSetting> SearchSettings => Ssa.SearchSettings;

	public Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager SearchTopologyManager => Ssa.SearchTopologyManager;

	public DataTable CrawlStatisticsByContentSource => new CrawlLog(Ssa).GetCrawlStatisticsByContentSource();

	public List<int> PluggableSecurityTrimmerIds
	{
		get
		{
			return Ssa.PluggableSecurityTrimmerIds;
		}
		set
		{
			Ssa.PluggableSecurityTrimmerIds = value;
		}
	}

	private SearchServiceApplication Ssa => SearchServiceApplication.GetApplication(ssaId);

	public Guid SearchServiceApplicationId => ssaId;

	internal SearchServiceApplicationAccessor(SearchServiceApplication ssa)
	{
		ssaId = ssa.Id;
	}

	public AbstractSystemClient GetSystemClient(IList<Uri> systemManagerLocations = null)
	{
		return Ssa.GetSystemClient(systemManagerLocations);
	}

	public int IsPaused()
	{
		return Ssa.IsPaused();
	}

	public bool isNullSsa()
	{
		return Ssa == null;
	}
}
