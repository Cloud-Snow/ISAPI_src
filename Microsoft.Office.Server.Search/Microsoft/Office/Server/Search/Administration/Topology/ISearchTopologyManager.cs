using System;
using System.Collections.Generic;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.SearchCore.Admin;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal interface ISearchTopologyManager
{
	Microsoft.Office.Server.Search.Administration.Topology.IPersistenceLayer Storage { get; }

	Microsoft.Office.Server.Search.Administration.Topology.ApplicationAdminLayer Admin { get; }

	ICollection<Microsoft.Office.Server.Search.Administration.Topology.SearchTopology> Topologies { get; }

	Microsoft.Office.Server.Search.Administration.Topology.SearchTopology ActiveTopology { get; }

	SearchServiceApplication SearchApplication { get; }

	IInternalSearchServiceApplication InternalSearchApplication { get; }

	Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor SearchApplicationAccessor { get; }

	AbstractSystemClient SystemManager { get; }

	Microsoft.Office.Server.Search.Administration.SearchApi SettingsSearchApi { get; }

	bool IsTopologyActivationInProgress { get; }

	bool IsRemoveAllNodesInProgress { get; }

	Microsoft.Office.Server.Search.Administration.IDbSession SqlSession { get; }

	string SearchAdminDatabaseConnectionString { get; }

	string SystemName { get; }

	IIndexControllerManagementAgent GetIndexControllerManagementAgent(string adminAgentName);

	IIndexClusterManagementAgent GetIndexClusterManagementAgent(string adminAgentName);

	bool IsRollbackPending();

	ISearchTopology Create();

	ISearchTopology Create(ISearchTopology existing);

	ISearchTopology CreateDefaultTopology(string serverName);

	AbstractSystemClient GetSystemClient();

	Microsoft.Office.Server.Search.Administration.Topology.SearchTopology GetTopology(Guid topologyId);

	void Activate(ISearchTopology topology);

	IEnumerable<Microsoft.Office.Server.Search.Administration.Topology.ISearchTopologyHandler> CreateTopologyHandlers();

	void SetTopologyState(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology activatingTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyStateActions action);

	void Reconnect();
}
