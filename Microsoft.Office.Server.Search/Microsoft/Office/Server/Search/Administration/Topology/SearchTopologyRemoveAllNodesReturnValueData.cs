using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

[Guid("171db6ce-086b-4eb8-9016-94dea5086150")]
internal class SearchTopologyRemoveAllNodesReturnValueData : SPPersistedObject
{
	[Persisted]
	private bool returnValue;

	public bool ReturnValue
	{
		get
		{
			return returnValue;
		}
		set
		{
			returnValue = value;
		}
	}

	public SearchTopologyRemoveAllNodesReturnValueData()
	{
	}

	private SearchTopologyRemoveAllNodesReturnValueData(string objectName)
		: base(objectName, SPFarm.Local)
	{
	}

	public static Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData GetInstance(string systemName)
	{
		string text = ObjectName(systemName);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData searchTopologyRemoveAllNodesReturnValueData = SPFarm.Local.GetChild<Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData>(text);
		if (searchTopologyRemoveAllNodesReturnValueData == null)
		{
			searchTopologyRemoveAllNodesReturnValueData = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData(text);
			searchTopologyRemoveAllNodesReturnValueData.Update();
		}
		return searchTopologyRemoveAllNodesReturnValueData;
	}

	public void DeleteExistingObject()
	{
		Delete();
		Unprovision();
		Uncache();
	}

	public static void DeleteExistingObject(string systemName)
	{
		string name = ObjectName(systemName);
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData child = SPFarm.Local.GetChild<Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyRemoveAllNodesReturnValueData>(name);
		if (child != null)
		{
			child.DeleteExistingObject();
		}
	}

	private static string ObjectName(string systemName)
	{
		return "ReturnValue-RemoveAllNodes-" + systemName;
	}
}
