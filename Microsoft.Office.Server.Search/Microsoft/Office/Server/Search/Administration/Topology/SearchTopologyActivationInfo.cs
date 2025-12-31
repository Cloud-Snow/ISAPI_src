using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

[Guid("7B7F0FEC-4F84-45C3-9EA7-FCBF67CB5755")]
internal class SearchTopologyActivationInfo : SPPersistedObject, ISearchTopologyActivationInfo
{
	private const string ObjectName = "SearchTopologyActivationInfo";

	[Persisted]
	private SearchTopologyActivationMarkers failurePoint;

	[Persisted]
	private Guid activatingTopologyId;

	[Persisted]
	private Guid previousTopologyId;

	[Persisted]
	private Guid applicationId;

	private SearchServiceApplication application;

	private SearchServiceApplication SearchApplication => application ?? (application = base.Farm.GetObject(applicationId) as SearchServiceApplication);

	public SearchTopologyActivationMarkers ActivationFailurePoint
	{
		get
		{
			Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo searchTopologyActivationInfo = (Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo)Clone();
			return searchTopologyActivationInfo.failurePoint;
		}
	}

	public ISearchTopology ActivatingTopology => SearchApplication.GetTopology(activatingTopologyId);

	public ISearchTopology PreviousTopology => SearchApplication.GetTopology(previousTopologyId);

	public SearchTopologyActivationInfo()
	{
	}

	private SearchTopologyActivationInfo(SPPersistedObject parent)
		: base("SearchTopologyActivationInfo", parent)
	{
		applicationId = parent.Id;
		failurePoint = SearchTopologyActivationMarkers.None;
	}

	public static Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo GetInstance(SearchServiceApplication searchServiceApplication)
	{
		Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo child = searchServiceApplication.GetChild<Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo>("SearchTopologyActivationInfo");
		if (child == null)
		{
			child = new Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo(searchServiceApplication);
			child.Update();
		}
		else
		{
			child = child.Clone() as Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyActivationInfo;
		}
		return child;
	}

	public void SetTopologyRollBackInfo(Guid previousTopologyId, Guid activatingTopologyId)
	{
		this.previousTopologyId = previousTopologyId;
		this.activatingTopologyId = activatingTopologyId;
		Update();
	}

	public void SetActivationMarker(SearchTopologyActivationMarkers activationMarker)
	{
		SearchTopologyActivationMarkers searchTopologyActivationMarkers = failurePoint;
		failurePoint = activationMarker;
		TimeSpan timeSpan = TimeSpan.FromMinutes(5.0);
		TimeSpan timeout = TimeSpan.FromSeconds(30.0);
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		while (true)
		{
			try
			{
				Update();
				break;
			}
			catch (ThreadAbortException)
			{
			}
			catch (OutOfMemoryException)
			{
				throw;
			}
			catch (Exception)
			{
				if ((double)stopwatch.ElapsedMilliseconds > timeSpan.TotalMilliseconds)
				{
					failurePoint = searchTopologyActivationMarkers;
					throw;
				}
			}
			Thread.Sleep(timeout);
		}
	}

	public void Clear()
	{
		failurePoint = SearchTopologyActivationMarkers.None;
		activatingTopologyId = Guid.Empty;
		previousTopologyId = Guid.Empty;
		Update();
	}
}
