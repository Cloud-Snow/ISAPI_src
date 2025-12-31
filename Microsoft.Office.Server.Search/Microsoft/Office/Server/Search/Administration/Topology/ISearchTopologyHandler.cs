using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal interface ISearchTopologyHandler
{
	Type ComponentType { get; }

	void Validate(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology);

	bool AddComponent(Component component);

	bool RemoveComponent(Component component);

	IEnumerable<Component> GetComponents();

	void ReadyComponents(IEnumerable<Component> components);

	void RedistributeData(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology);

	void ActivateTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology);
}
