using System;
using System.Collections;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ServerCollection : TopologyObjectCollectionBase
{
	/// <summary>Obsolete.</summary>
	/// <param name="serverId"></param>
	public Server this[Guid serverId]
	{
		get
		{
			if (Guid.Empty == serverId)
			{
				return null;
			}
			Server result = null;
			SPServer value = base.Farm.Servers.GetValue<SPServer>(serverId);
			if (null != value)
			{
				result = new Server(base.TopologyManager, value);
			}
			return result;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="name"></param>
	public Server this[string name]
	{
		get
		{
			if (name == null)
			{
				return null;
			}
			Server result = null;
			SPServer value = base.Farm.Servers.GetValue<SPServer>(name);
			if (null != value)
			{
				result = new Server(base.TopologyManager, value);
			}
			return result;
		}
	}

	/// <summary>Obsolete.</summary>
	public Server Current => new Server(base.TopologyManager, SPServer.Local);

	internal ServerCollection(TopologyManager tm)
		: base(tm)
	{
	}

	/// <summary>Obsolete.</summary>
	protected override SqlDataReader InitializeSqlCollection()
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="dr"></param>
	protected override object CreateSqlCollectionItem(SqlDataReader dr)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	protected override IEnumerator InitializeCollection()
	{
		foreach (SPServer server in base.Farm.Servers)
		{
			yield return server;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="spServer"></param>
	protected override object CreateCollectionItem(object spServer)
	{
		return new Server(base.TopologyManager, (SPServer)spServer);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	public Server Add(Server server)
	{
		if (server == null)
		{
			throw new ArgumentNullException("server");
		}
		server.TopologyManager = base.TopologyManager;
		server.Commit();
		return server;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="serverId"></param>
	public void Remove(Guid serverId)
	{
		if (Guid.Empty == serverId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "serverId");
		}
		base.Farm.Servers.Remove(serverId);
	}
}
