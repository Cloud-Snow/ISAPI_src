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
public class DatabaseCollection : TopologyObjectCollectionBase
{
	private SPWebApplication m_WebApplication;

	private SPDatabaseServiceInstance m_DatabaseServiceInstance;

	/// <summary>Obsolete.</summary>
	/// <param name="databaseId"></param>
	public Database this[Guid databaseId]
	{
		get
		{
			if (Guid.Empty == databaseId)
			{
				return null;
			}
			SPDatabase sPDatabase = GetSPDatabase(databaseId);
			if (null == sPDatabase)
			{
				return null;
			}
			return new Database(base.TopologyManager, sPDatabase);
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	protected internal DatabaseCollection(TopologyManager tm)
		: base(tm)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="virtualServer"></param>
	protected internal DatabaseCollection(TopologyManager tm, VirtualServer virtualServer)
		: base(tm)
	{
		if (virtualServer == null)
		{
			throw new ArgumentNullException("virtualServer");
		}
		if (Guid.Empty == virtualServer.ID)
		{
			throw new ArgumentOutOfRangeException("virtualServer");
		}
		m_WebApplication = virtualServer.WebApplication;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="service"></param>
	protected internal DatabaseCollection(TopologyManager tm, DatabaseService service)
		: base(tm)
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		if (Guid.Empty == service.ID)
		{
			throw new ArgumentException("Value does not have a valid object identifier. (Guid.Empty)", "service");
		}
		m_DatabaseServiceInstance = service.SPDatabaseServiceInstance;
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
		if (null != m_DatabaseServiceInstance)
		{
			foreach (SPDatabase database in m_DatabaseServiceInstance.Databases)
			{
				yield return database;
			}
			yield break;
		}
		if (null != m_WebApplication)
		{
			foreach (SPContentDatabase contentDatabase in m_WebApplication.ContentDatabases)
			{
				yield return contentDatabase;
			}
			yield break;
		}
		foreach (SPServer spServer in base.Farm.Servers)
		{
			SPDatabaseServiceInstanceCollection spDatabaseServiceInstances = new SPDatabaseServiceInstanceCollection(spServer);
			foreach (SPDatabaseServiceInstance spDatabaseServiceInstance in spDatabaseServiceInstances)
			{
				foreach (SPDatabase database2 in spDatabaseServiceInstance.Databases)
				{
					yield return database2;
				}
			}
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="database"></param>
	protected override object CreateCollectionItem(object database)
	{
		return new Database(base.TopologyManager, (SPDatabase)database);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="database"></param>
	public Database Add(Database database)
	{
		if (database == null)
		{
			throw new ArgumentNullException("database");
		}
		database.TopologyManager = base.TopologyManager;
		database.Commit();
		return database;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="databaseId"></param>
	public void Remove(Guid databaseId)
	{
		if (Guid.Empty == databaseId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "databaseId");
		}
		SPDatabase sPDatabase = GetSPDatabase(databaseId);
		if (!(null == sPDatabase))
		{
			sPDatabase.Delete();
		}
	}

	internal void Delete(Guid databaseId)
	{
		if (Guid.Empty == databaseId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "databaseId");
		}
		SPDatabase sPDatabase = GetSPDatabase(databaseId);
		if (!(null == sPDatabase))
		{
			sPDatabase.Status = SPObjectStatus.Offline;
			sPDatabase.Update();
			sPDatabase.Unprovision();
			sPDatabase.Delete();
		}
	}

	private SPDatabase GetSPDatabase(Guid databaseId)
	{
		if (Guid.Empty == databaseId)
		{
			return null;
		}
		SPDatabase sPDatabase = null;
		if (null != m_DatabaseServiceInstance)
		{
			sPDatabase = m_DatabaseServiceInstance.Databases.GetValue<SPDatabase>(databaseId);
		}
		else
		{
			foreach (SPServer server in base.Farm.Servers)
			{
				SPDatabaseServiceInstanceCollection sPDatabaseServiceInstanceCollection = new SPDatabaseServiceInstanceCollection(server);
				foreach (SPDatabaseServiceInstance item in sPDatabaseServiceInstanceCollection)
				{
					SPDatabaseCollection databases = item.Databases;
					sPDatabase = databases.GetValue<SPDatabase>(databaseId);
					if (null != sPDatabase)
					{
						return sPDatabase;
					}
				}
			}
		}
		return sPDatabase;
	}
}
