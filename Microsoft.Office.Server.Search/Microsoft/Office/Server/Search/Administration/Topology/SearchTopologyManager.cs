using System;
using System.Collections.Generic;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.SearchCore.Admin;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class SearchTopologyManager : Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyManager
{
	private string systemName;

	public Microsoft.Office.Server.Search.Administration.Topology.IPersistenceLayer Storage { get; private set; }

	public Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer Admin { get; private set; }

	public ICollection<Microsoft.Office.Server.Search.Administration.Topology.SearchTopology> Topologies => Storage.LoadAllTopologies();

	public Microsoft.Office.Server.Search.Administration.Topology.SearchTopology ActiveTopology => Storage.GetActiveTopology();

	public SearchServiceApplication SearchApplication { get; private set; }

	public IInternalSearchServiceApplication InternalSearchApplication { get; private set; }

	public Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor SearchApplicationAccessor { get; private set; }

	public AbstractSystemClient SystemManager
	{
		get
		{
			if (Admin.SystemManager == null && !Admin.Reconnect())
			{
				throw new InvalidOperationException("Unable to connect to the system manager");
			}
			return Admin.SystemManager;
		}
	}

	public Microsoft.Office.Server.Search.Administration.SearchApi SettingsSearchApi => SearchApplication.SettingsSearchApi;

	public string SearchAdminDatabaseConnectionString => SearchApplication.SearchAdminDatabaseConnectionString;

	public bool IsTopologyActivationInProgress => GetActivationJob(Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition.GetJobName(SearchApplication)) != null;

	public bool IsRemoveAllNodesInProgress => Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesJobDefinition.GetJob(systemName) != null;

	public Microsoft.Office.Server.Search.Administration.IDbSession SqlSession => new Microsoft.Office.Server.Search.Administration.FailoverSqlSession(SearchApplication.SearchAdminDatabase.SqlSession);

	public string SystemName => systemName ?? (systemName = Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyUtils.GenerateSystemName(SearchApplication.ApplicationName));

	public IIndexControllerManagementAgent GetIndexControllerManagementAgent(string adminAgentName)
	{
		return SystemManager.GetManagementAgentClient<IIndexControllerManagementAgent>(SystemManager.NodeName, adminAgentName);
	}

	public IIndexClusterManagementAgent GetIndexClusterManagementAgent(string adminAgentName)
	{
		return SystemManager.GetManagementAgentClient<IIndexClusterManagementAgent>(SystemManager.NodeName, adminAgentName);
	}

	public AbstractSystemClient GetSystemClient()
	{
		return SearchApplication.GetSystemClient();
	}

	public bool IsRollbackPending()
	{
		return Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo.GetInstance(SearchApplication).ActivationFailurePoint != SearchTopologyActivationMarkers.None;
	}

	public SearchTopologyManager(SearchServiceApplication ssa)
	{
		SearchApplication = ssa;
		InternalSearchApplication = ssa;
		SearchApplicationAccessor = new Microsoft.Office.Server.Search.Administration.SearchServiceApplicationAccessor(ssa);
		Admin = new Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer(this);
		Storage = new Microsoft.Office.Server.Search.Administration.Topology.PersistenceLayer(SqlSession, this);
	}

	public ISearchTopology Create()
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopology(this);
		searchTopology.StoreWithoutSkuValidation();
		return searchTopology;
	}

	public ISearchTopology Create(ISearchTopology existing)
	{
		ISearchTopology searchTopology = ((Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)existing).CloneWithoutSkuValidation();
		((Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)searchTopology).StoreWithoutSkuValidation();
		return searchTopology;
	}

	public ISearchTopology CreateDefaultTopology(string serverName)
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopology(this);
		AdminComponent component = new AdminComponent(serverName);
		searchTopology.AddComponentWithoutSkuValidation(component);
		ContentProcessingComponent component2 = new ContentProcessingComponent(serverName);
		searchTopology.AddComponentWithoutSkuValidation(component2);
		QueryProcessingComponent component3 = new QueryProcessingComponent(serverName);
		searchTopology.AddComponentWithoutSkuValidation(component3);
		IndexComponent component4 = new IndexComponent(serverName, 0u);
		searchTopology.AddComponentWithoutSkuValidation(component4);
		AnalyticsProcessingComponent component5 = new AnalyticsProcessingComponent(serverName);
		searchTopology.AddComponentWithoutSkuValidation(component5);
		CrawlComponent component6 = new CrawlComponent(serverName);
		searchTopology.AddComponentWithoutSkuValidation(component6);
		searchTopology.StoreWithoutSkuValidation();
		return searchTopology;
	}

	public Microsoft.Office.Server.Search.Administration.Topology.SearchTopology GetTopology(Guid topologyId)
	{
		return Storage.LoadTopology(topologyId);
	}

	public void Activate(ISearchTopology topology)
	{
		((Microsoft.Office.Server.Search.Administration.Topology.SearchTopology)topology).ActivateSilently();
	}

	public IEnumerable<Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler> CreateTopologyHandlers()
	{
		List<Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler> list = new List<Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler>();
		list.Add(new Microsoft.Office.Server.Search.Administration.Topology.AdminTopologyHandler(this));
		list.Add(new Microsoft.Office.Server.Search.Administration.Topology.QueryProcessingTopologyHandler(this));
		list.Add(new Microsoft.Office.Server.Search.Administration.Topology.ContentProcessingTopologyHandler(this));
		list.Add(new Microsoft.Office.Server.Search.Administration.Topology.AnalyticsProcessingTopologyHandler(this));
		list.Add(new Microsoft.Office.Server.Search.Administration.Topology.CrawlTopologyHandler(this));
		list.Add(new Microsoft.Office.Server.Search.Administration.Topology.IndexTopologyHandler(this, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology.GetSettings(SearchApplicationAccessor)));
		return list;
	}

	public static Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition GetActivationJob(string jobName)
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition searchTopologyActivationJobDefinition = SearchService.Service.JobDefinitions.GetValue<Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition>(jobName);
		if (searchTopologyActivationJobDefinition != null)
		{
			searchTopologyActivationJobDefinition = searchTopologyActivationJobDefinition.Clone() as Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationJobDefinition;
		}
		return searchTopologyActivationJobDefinition;
	}

	public void SetTopologyState(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology activatingTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions action)
	{
		switch (action)
		{
		case Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Success:
			activatingTopology.State = SearchTopologyState.Active;
			previousTopology.State = SearchTopologyState.Inactive;
			break;
		case Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Transition:
			activatingTopology.State = SearchTopologyState.Activating;
			previousTopology.State = SearchTopologyState.Deactivating;
			break;
		case Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions.Revert:
			activatingTopology.State = SearchTopologyState.Inactive;
			previousTopology.State = SearchTopologyState.Active;
			break;
		}
		Storage.StoreTopology(activatingTopology);
		Storage.StoreTopology(previousTopology);
	}

	public void Reconnect()
	{
		if (!Admin.Reconnect())
		{
			throw new InvalidOperationException("Unable to connect to the system manager");
		}
	}
}
