using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration.Topology;

public interface ISearchTopology
{
	SearchTopologyState State { get; }

	Guid TopologyId { get; }

	DateTime CreationDate { get; }

	int ComponentCount { get; }

	void Activate();

	void Store();

	void Delete();

	void Synchronize();

	void Validate();

	ISearchTopology Clone();

	void AddComponent(ISearchComponent component);

	void RemoveComponent(ISearchComponent component);

	IEnumerable<ISearchComponent> GetComponents();

	void RecoverAdminComponent(AdminComponent adminComponent, string serverName);
}
