using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

[Guid("D513D13D-DD24-4FBE-9FF9-73D59F980523")]
internal class SearchTopologyActivationExceptionData : SPPersistedObject
{
	private const string ObjectName = "SearchTopologyActivationExceptionData";

	[Persisted]
	private string message;

	public string Message
	{
		get
		{
			return message;
		}
		set
		{
			message = value;
		}
	}

	public SearchTopologyActivationExceptionData()
	{
	}

	private SearchTopologyActivationExceptionData(SPPersistedObject parent)
		: base("SearchTopologyActivationExceptionData", parent)
	{
	}

	public static Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData GetInstance(SearchServiceApplication searchServiceApplication)
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData searchTopologyActivationExceptionData = searchServiceApplication.GetChild<Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData>("SearchTopologyActivationExceptionData");
		if (searchTopologyActivationExceptionData == null)
		{
			searchTopologyActivationExceptionData = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationExceptionData(searchServiceApplication);
			searchTopologyActivationExceptionData.Update();
		}
		return searchTopologyActivationExceptionData;
	}

	public void Clear()
	{
		message = string.Empty;
		Update();
	}
}
