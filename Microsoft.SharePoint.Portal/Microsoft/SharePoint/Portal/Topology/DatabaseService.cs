using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the Microsoft.SharePoint.Administration namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DatabaseService : Service
{
	/// <summary>Obsolete.</summary>
	public static readonly Guid ServiceClass = new Guid("{EE5C0FF4-B182-42A3-A6E7-E12F54A4AF13}");

	internal SPDatabaseServiceInstance SPDatabaseServiceInstance => (SPDatabaseServiceInstance)PersistedObject;

	/// <summary>Obsolete.</summary>
	public DatabaseCollection Databases => new DatabaseCollection(base.TopologyManager, this);

	internal string DataSource => SqlConnectionString.GetNormalizedDataSource(SPDatabaseServiceInstance.Server.Address, SPDatabaseServiceInstance.Instance);

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	public DatabaseService(Server server)
		: this(server, string.Empty)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	/// <param name="instance"></param>
	public DatabaseService(Server server, string instance)
		: base(ServiceClass, instance, server)
	{
		if (instance == null)
		{
			instance = string.Empty;
		}
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		SPDatabaseService value = local.Services.GetValue<SPDatabaseService>(string.Empty);
		SPDatabaseServiceInstance persistedObject = new SPDatabaseServiceInstance(instance, server.SPServer, value);
		Initialize(persistedObject);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="serviceInstance"></param>
	protected internal DatabaseService(TopologyManager tm, SPDatabaseServiceInstance serviceInstance)
		: base(tm, ServiceClass, serviceInstance)
	{
	}
}
