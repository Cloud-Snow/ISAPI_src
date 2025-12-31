using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class SearchTopologyDao : Microsoft.Office.Server.Search.Administration.Topology.BaseDao<Microsoft.Office.Server.Search.Administration.Topology.SearchTopology>
{
	private const string FieldTopologyId = "TopologyId";

	private const string FieldCreationDate = "CreationDate";

	private const string FieldState = "State";

	private readonly Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager;

	public SearchTopologyDao(Microsoft.Office.Server.Search.Administration.IDbSession session, Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager)
		: base(session)
	{
		this.manager = manager;
	}

	public override Microsoft.Office.Server.Search.Administration.Topology.SearchTopology Load(Guid guid)
	{
		return LoadFirst("SELECT * FROM MSSTopologyState WHERE TopologyId = @TopologyId", new Dictionary<string, object> { { "@TopologyId", guid } });
	}

	public Microsoft.Office.Server.Search.Administration.Topology.SearchTopology LoadActive()
	{
		return LoadFirst("SELECT * FROM MSSTopologyState WHERE State = @State OR State = @State2 ORDER BY State", new Dictionary<string, object>
		{
			{ "@State", 1 },
			{ "@State2", 3 }
		});
	}

	public override List<Microsoft.Office.Server.Search.Administration.Topology.SearchTopology> LoadAllForParent(Guid parentGuid)
	{
		return LoadAll("SELECT * FROM MSSTopologyState ORDER BY CreationDate");
	}

	public override void Store(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology t)
	{
		string cmdText;
		if (t.TopologyId == default(Guid))
		{
			t.TopologyId = SqlSession.GetNewGuid();
			cmdText = "INSERT INTO MSSTopologyState (CreationDate, State, TopologyId) VALUES (@CreationDate, @State, @TopologyId)";
		}
		else
		{
			cmdText = "UPDATE MSSTopologyState SET CreationDate = @CreationDate, State = @State WHERE TopologyId = @TopologyId";
		}
		using SqlCommand sqlCommand = new SqlCommand(cmdText);
		sqlCommand.Parameters.AddWithValue("@TopologyId", t.TopologyId);
		sqlCommand.Parameters.AddWithValue("@CreationDate", t.CreationDate);
		sqlCommand.Parameters.AddWithValue("@State", t.State);
		SqlSession.ExecuteNonQuery(sqlCommand);
	}

	protected override Microsoft.Office.Server.Search.Administration.Topology.SearchTopology Load(IDataRecord record)
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopology(manager);
		searchTopology.TopologyId = (Guid)record["TopologyId"];
		searchTopology.CreationDate = (DateTime)record["CreationDate"];
		searchTopology.State = (SearchTopologyState)record["State"];
		return searchTopology;
	}

	public override void LoadReferences(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology t)
	{
		t.Components = new Microsoft.Office.Server.Search.Administration.Topology.ComponentDao(SqlSession).LoadAllForParent(t.TopologyId);
	}

	public bool Delete(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology t)
	{
		using SqlCommand sqlCommand = new SqlCommand("DELETE FROM MSSTopologyState WHERE TopologyId = @TopologyId");
		sqlCommand.Parameters.AddWithValue("@TopologyId", t.TopologyId);
		return SqlSession.ExecuteNonQuery(sqlCommand) > 0;
	}
}
