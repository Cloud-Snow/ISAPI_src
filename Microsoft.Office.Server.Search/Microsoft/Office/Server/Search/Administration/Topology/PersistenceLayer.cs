using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal sealed class PersistenceLayer : Microsoft.Office.Server.Search.Administration.Topology.IPersistenceLayer
{
	private readonly Microsoft.Office.Server.Search.Administration.IDbSession sqlSession;

	public Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager Manager { get; set; }

	public PersistenceLayer(Microsoft.Office.Server.Search.Administration.IDbSession session)
	{
		sqlSession = session;
	}

	public PersistenceLayer(Microsoft.Office.Server.Search.Administration.IDbSession session, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager)
		: this(session)
	{
		Manager = manager;
	}

	public Microsoft.Office.Server.Search.Administration.Topology.SearchTopology LoadTopology(Guid topologyId)
	{
		return new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyDao(sqlSession, Manager).Load(topologyId);
	}

	public Microsoft.Office.Server.Search.Administration.Topology.SearchTopology GetActiveTopology()
	{
		return new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyDao(sqlSession, Manager).LoadActive();
	}

	private void StoreComponents(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		Microsoft.Office.Server.Search.Administration.Topology.ComponentDao componentDao = new Microsoft.Office.Server.Search.Administration.Topology.ComponentDao(sqlSession);
		List<Component> list = componentDao.LoadAllForParent(topology.TopologyId);
		foreach (Component component in topology.Components)
		{
			component.TopologyId = topology.TopologyId;
			componentDao.Store(component);
			Guid componentId = component.ComponentId;
			list.RemoveAll((Component x) => x.ComponentId == componentId);
		}
		foreach (Component item in list)
		{
			componentDao.Delete(item);
		}
	}

	public void StoreTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyDao(sqlSession, Manager).Store(topology);
		StoreComponents(topology);
	}

	public bool DeleteTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology)
	{
		return new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyDao(sqlSession, Manager).Delete(searchTopology);
	}

	public List<Microsoft.Office.Server.Search.Administration.Topology.SearchTopology> LoadAllTopologies()
	{
		return new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyDao(sqlSession, Manager).LoadAllForParent(Guid.Empty);
	}

	public Component LoadComponent(Guid componentId)
	{
		return new Microsoft.Office.Server.Search.Administration.Topology.ComponentDao(sqlSession).Load(componentId);
	}

	public void StoreComponent(Component component)
	{
		new Microsoft.Office.Server.Search.Administration.Topology.ComponentDao(sqlSession).Store(component);
	}
}
