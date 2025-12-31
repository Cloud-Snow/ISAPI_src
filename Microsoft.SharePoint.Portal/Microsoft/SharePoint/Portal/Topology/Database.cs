using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Database : TopologyObjectBase
{
	internal const string DatabaseOwnerRole = "db_owner";

	internal const string PortalWriterRole = "sps_writer";

	internal SPDatabase SPDatabase => (SPDatabase)PersistedObject;

	/// <summary>Obsolete.</summary>
	public string Name
	{
		get
		{
			return SPDatabase.Name;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			SPDatabase.Name = value;
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public int SiteCount
	{
		get
		{
			SPContentDatabase sPContentDatabase = SPDatabase as SPContentDatabase;
			if (null != sPContentDatabase)
			{
				return sPContentDatabase.CurrentSiteCount;
			}
			return 0;
		}
	}

	/// <summary>Obsolete.</summary>
	public int SiteCountWarning
	{
		get
		{
			SPContentDatabase sPContentDatabase = SPDatabase as SPContentDatabase;
			if (null != sPContentDatabase)
			{
				return sPContentDatabase.WarningSiteCount;
			}
			return -1;
		}
		set
		{
			SPContentDatabase sPContentDatabase = SPDatabase as SPContentDatabase;
			if (null != sPContentDatabase)
			{
				sPContentDatabase.WarningSiteCount = value;
			}
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public int SiteCountLimit
	{
		get
		{
			SPContentDatabase sPContentDatabase = SPDatabase as SPContentDatabase;
			if (null != sPContentDatabase)
			{
				return sPContentDatabase.MaximumSiteCount;
			}
			return -1;
		}
		set
		{
			SPContentDatabase sPContentDatabase = SPDatabase as SPContentDatabase;
			if (null != sPContentDatabase)
			{
				sPContentDatabase.MaximumSiteCount = value;
			}
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	protected internal Guid DatabaseServiceId
	{
		get
		{
			return SPDatabase.ServiceInstance.Id;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	public DatabaseService DatabaseService
	{
		get
		{
			if (base.TopologyManager == null)
			{
				throw new InvalidOperationException();
			}
			return new DatabaseService(base.TopologyManager, SPDatabase.ServiceInstance);
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	protected internal Guid VirtualServerId
	{
		get
		{
			return VirtualServer?.ID ?? Guid.Empty;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	public VirtualServer VirtualServer
	{
		get
		{
			if (base.TopologyManager == null)
			{
				throw new InvalidOperationException();
			}
			SPContentDatabase sPContentDatabase = SPDatabase as SPContentDatabase;
			if (null != sPContentDatabase)
			{
				SPWebApplication webApplication = sPContentDatabase.WebApplication;
				if (null != webApplication)
				{
					return new VirtualServer(base.TopologyManager, webApplication);
				}
			}
			return null;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Obsolete.</summary>
	public Version SchemaVersion => GetPortalSchemaVersion(SPDatabase);

	/// <summary>Obsolete.</summary>
	public SqlConnectionString SqlConnectionString => new SqlConnectionString(SPDatabase.DatabaseConnectionString);

	internal SqlSession SqlSession
	{
		get
		{
			SPDatabase sPDatabase = SPDatabase;
			if (null == sPDatabase)
			{
				return null;
			}
			string databaseConnectionString = sPDatabase.DatabaseConnectionString;
			if (databaseConnectionString == null || databaseConnectionString.Length == 0)
			{
				return null;
			}
			return new SqlSession(databaseConnectionString);
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="name"></param>
	/// <param name="virtualServer"></param>
	/// <param name="databaseService"></param>
	public Database(string name, VirtualServer virtualServer, DatabaseService databaseService)
		: this(name, -1, -1, virtualServer, databaseService)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="name"></param>
	/// <param name="siteCountWarning"></param>
	/// <param name="siteCountLimit"></param>
	/// <param name="virtualServer"></param>
	/// <param name="databaseService"></param>
	public Database(string name, int siteCountWarning, int siteCountLimit, VirtualServer virtualServer, DatabaseService databaseService)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (siteCountWarning > siteCountLimit)
		{
			throw new ArgumentOutOfRangeException("siteCountWarning");
		}
		if (virtualServer == null)
		{
			throw new ArgumentNullException("virtualServer");
		}
		if (databaseService == null)
		{
			throw new ArgumentNullException("databaseService");
		}
		SPDatabase persistedObject = new SPDatabase(name, databaseService.SPDatabaseServiceInstance);
		Initialize(persistedObject);
	}

	internal Database(TopologyManager tm, SPDatabase database)
		: base(tm)
	{
		if (null == database)
		{
			throw new ArgumentNullException("database");
		}
		Initialize(database);
	}

	internal static Version GetPortalSchemaVersion(SPDatabase spDatabase)
	{
		if (null == spDatabase)
		{
			throw new ArgumentNullException("spDatabase");
		}
		return new Version("12.0.0.0");
	}

	internal static long GetVersion(SPDatabase spDatabase)
	{
		if (null == spDatabase)
		{
			throw new ArgumentNullException("spDatabase");
		}
		return spDatabase.Version;
	}

	/// <summary>Obsolete.</summary>
	public void UpdateUserRights()
	{
	}

	internal static void PrepareForPortalRecovery(SqlSession session, string userProfileDatabaseServer, string userProfileDatabaseName, string servicesDatabaseServer, string servicesDatabaseName)
	{
		throw new NotSupportedException();
	}
}
