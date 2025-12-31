using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal interface IPersistenceLayer
{
	Microsoft.Office.Server.Search.Administration.Topology.SearchTopology LoadTopology(Guid topologyId);

	void StoreTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology);

	bool DeleteTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology);

	List<Microsoft.Office.Server.Search.Administration.Topology.SearchTopology> LoadAllTopologies();

	Component LoadComponent(Guid componentId);

	void StoreComponent(Component component);

	Microsoft.Office.Server.Search.Administration.Topology.SearchTopology GetActiveTopology();
}
