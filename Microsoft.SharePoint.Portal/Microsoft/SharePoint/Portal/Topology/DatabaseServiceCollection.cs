using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DatabaseServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new DatabaseService this[Guid serviceId] => (DatabaseService)base[serviceId];

	internal DatabaseServiceCollection(TopologyManager tm)
		: base(tm, DatabaseService.ServiceClass)
	{
	}

	internal DatabaseServiceCollection(TopologyManager tm, Server server)
		: base(tm, DatabaseService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="databaseService"></param>
	public DatabaseService Add(DatabaseService databaseService)
	{
		return (DatabaseService)Add((Service)databaseService);
	}
}
