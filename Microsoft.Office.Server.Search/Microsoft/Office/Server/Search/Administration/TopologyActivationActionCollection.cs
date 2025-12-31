using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class TopologyActivationActionCollection : UpdatableCollection<int, Microsoft.Office.Server.Search.Administration.TopologyActivationAction>
{
	private Guid topologyId;

	private SearchServiceApplication application;

	private Dictionary<string, Microsoft.Office.Server.Search.Administration.TopologyActivationAction> actionsByName;

	internal SearchServiceApplication SearchApplication => application;

	public Microsoft.Office.Server.Search.Administration.TopologyActivationAction this[string name]
	{
		get
		{
			EnsureRefresh();
			return actionsByName[name];
		}
	}

	internal TopologyActivationActionCollection(SearchServiceApplication application, Guid topologyId)
	{
		this.application = application;
		this.topologyId = topologyId;
	}

	public bool Contains(string name)
	{
		EnsureRefresh();
		return actionsByName.ContainsKey(name);
	}

	public bool TryGetValue(string name, out Microsoft.Office.Server.Search.Administration.TopologyActivationAction value)
	{
		return actionsByName.TryGetValue(name, out value);
	}

	public Microsoft.Office.Server.Search.Administration.TopologyActivationAction Create(string name)
	{
		Microsoft.Office.Server.Search.Administration.SearchApi.TopologyActivationActionInfo source = application.SettingsSearchApi.CreateTopologyActivationAction(name, topologyId);
		Microsoft.Office.Server.Search.Administration.TopologyActivationAction topologyActivationAction = new Microsoft.Office.Server.Search.Administration.TopologyActivationAction(this, source);
		values.Add(topologyActivationAction.Id, topologyActivationAction);
		actionsByName.Add(topologyActivationAction.Name, topologyActivationAction);
		return topologyActivationAction;
	}

	public Microsoft.Office.Server.Search.Administration.TopologyActivationAction EnsureAction(string name)
	{
		EnsureRefresh();
		if (TryGetValue(name, out var value))
		{
			return value;
		}
		return Create(name);
	}

	public void DeleteAll()
	{
		application.SettingsSearchApi.DeleteTopologyActivationActions(topologyId);
		values = new Dictionary<int, Microsoft.Office.Server.Search.Administration.TopologyActivationAction>();
		actionsByName = new Dictionary<string, Microsoft.Office.Server.Search.Administration.TopologyActivationAction>();
	}

	protected override void Refresh()
	{
		Dictionary<int, Microsoft.Office.Server.Search.Administration.TopologyActivationAction> dictionary = new Dictionary<int, Microsoft.Office.Server.Search.Administration.TopologyActivationAction>();
		Dictionary<string, Microsoft.Office.Server.Search.Administration.TopologyActivationAction> dictionary2 = new Dictionary<string, Microsoft.Office.Server.Search.Administration.TopologyActivationAction>();
		foreach (Microsoft.Office.Server.Search.Administration.SearchApi.TopologyActivationActionInfo topologyActivationAction in application.SettingsSearchApi.GetTopologyActivationActions(topologyId))
		{
			if (values != null && values.TryGetValue(topologyActivationAction.id, out var value))
			{
				value.Refresh(topologyActivationAction);
			}
			else
			{
				value = new Microsoft.Office.Server.Search.Administration.TopologyActivationAction(this, topologyActivationAction);
			}
			dictionary.Add(topologyActivationAction.id, value);
			dictionary2.Add(topologyActivationAction.name, value);
		}
		values = dictionary;
		actionsByName = dictionary2;
	}
}
