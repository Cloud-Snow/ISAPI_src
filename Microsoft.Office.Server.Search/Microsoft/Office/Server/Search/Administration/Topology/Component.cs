using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

public abstract class Component : ISearchComponent
{
	private string cachedServerName;

	private bool serverNameCacheExpired;

	internal abstract string AdminAgentName { get; }

	public Guid ComponentId { get; internal set; }

	public Guid TopologyId { get; internal set; }

	public Guid ServerId { get; internal set; }

	public string Name { get; internal set; }

	public string ServerName
	{
		get
		{
			if (cachedServerName == null || serverNameCacheExpired)
			{
				SPServer sPServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetSPServer(ServerId);
				cachedServerName = ((sPServer == null) ? null : sPServer.Name);
			}
			serverNameCacheExpired = false;
			return cachedServerName;
		}
		internal set
		{
			SPServer sPServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetSPServer(value);
			if (sPServer == null)
			{
				throw new InvalidTopologyException("Could not find a valid server in the farm with server name : " + value);
			}
			ServerId = sPServer.Id;
			serverNameCacheExpired = true;
		}
	}

	public bool ExperimentalComponent
	{
		get
		{
			return false;
		}
		set
		{
			if (value)
			{
				throw new InvalidTopologyException("Setting ExperimentalComponent to true is not supported");
			}
		}
	}

	internal Dictionary<string, string> Properties { get; set; }

	protected Component()
	{
		Properties = new Dictionary<string, string>();
	}

	protected Component(string serverName)
		: this()
	{
		SPServer sPServer = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetSPServer(serverName);
		if (sPServer == null)
		{
			throw new InvalidTopologyException("Could not find a valid server in the farm with server name : " + serverName);
		}
		ServerId = sPServer.Id;
	}

	protected Component(Guid serverId)
		: this()
	{
		ServerId = serverId;
	}

	public IEnumerable<KeyValuePair<string, string>> GetProperties()
	{
		foreach (KeyValuePair<string, string> property in Properties)
		{
			yield return property;
		}
	}

	internal virtual void Validate()
	{
		if (ServerId == Guid.Empty)
		{
			throw new InvalidTopologyException("A component needs to have a server id set.");
		}
		if (string.IsNullOrWhiteSpace(ServerName))
		{
			throw new InvalidTopologyException("A component needs to have a server name set.");
		}
		if (string.IsNullOrWhiteSpace(Name))
		{
			throw new InvalidTopologyException("A component needs to have a name set.");
		}
		if (ComponentId == Guid.Empty)
		{
			throw new InvalidTopologyException("A component needs to have a component identifier set.");
		}
		if (TopologyId == Guid.Empty)
		{
			throw new InvalidTopologyException("A component needs to have a topology identifier set.");
		}
		if (!EqualsDeployment(this))
		{
			throw new InvalidTopologyException("Component does not have all deployment properties set to valid values");
		}
	}

	internal Component Clone()
	{
		Component component = (Component)MemberwiseClone();
		component.ComponentId = default(Guid);
		component.TopologyId = default(Guid);
		component.Properties = new Dictionary<string, string>(Properties);
		return component;
	}

	internal virtual bool EqualsDeployment(Component other)
	{
		if (other.GetType() == GetType() && string.Equals(other.Name, Name))
		{
			return other.ServerId.Equals(ServerId);
		}
		return false;
	}

	public override string ToString()
	{
		return $"{GetType().Name}[{Name}, {ComponentId}] part of {TopologyId} on {ServerName}.";
	}
}
