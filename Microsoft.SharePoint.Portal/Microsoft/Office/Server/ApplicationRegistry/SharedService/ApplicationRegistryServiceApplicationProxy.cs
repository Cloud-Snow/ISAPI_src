using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.SharedService;

[Guid("423F8D6C-4274-4221-BA88-78AC060B00E1")]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ApplicationRegistryServiceApplicationProxy : SPServiceApplicationProxy, IBackupRestore
{
	private const string UpgradedSspIdName = "UpgradedSspId";

	[Persisted]
	private ApplicationRegistryServiceDatabase serviceDatabase;

	[Persisted]
	private string delegatedConnectionString;

	[Persisted]
	private Guid upgradedSspId = Guid.Empty;

	private SqlSession sqlSession;

	private object syncRoot = new object();

	public Guid UpgradedSspId
	{
		get
		{
			return upgradedSspId;
		}
		internal set
		{
			upgradedSspId = value;
		}
	}

	internal SqlSession SqlSession
	{
		get
		{
			if (sqlSession == null)
			{
				lock (syncRoot)
				{
					if (sqlSession == null)
					{
						sqlSession = new SqlSession(GetDatabaseConnectionString());
					}
				}
			}
			return sqlSession;
		}
	}

	public override string TypeName => StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationProxyTypeName);

	bool IBackupRestore.CanRenameOnRestore => false;

	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired => 0uL;

	Guid IBackupRestore.Id
	{
		get
		{
			return base.Id;
		}
		set
		{
			base.Id = value;
		}
	}

	string IBackupRestore.Name
	{
		get
		{
			return base.Name;
		}
		set
		{
			base.Name = value;
		}
	}

	public ApplicationRegistryServiceApplicationProxy()
	{
	}

	internal ApplicationRegistryServiceApplicationProxy(string name, ApplicationRegistryServiceProxy serviceProxy, ApplicationRegistryServiceDatabase database)
		: base(name, serviceProxy)
	{
		serviceDatabase = database;
	}

	internal ApplicationRegistryServiceApplicationProxy(string name, ApplicationRegistryServiceProxy serviceProxy, string delegatedConnectionString)
		: base(name, serviceProxy)
	{
		this.delegatedConnectionString = delegatedConnectionString;
	}

	internal string GetDatabaseConnectionString()
	{
		if (serviceDatabase != null)
		{
			return serviceDatabase.DatabaseConnectionString;
		}
		return delegatedConnectionString;
	}

	internal static ApplicationRegistryServiceApplicationProxy CreateDelegatedApplicationProxy(string name, string databaseConenctionString)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (string.IsNullOrEmpty(databaseConenctionString))
		{
			throw new ArgumentNullException("databaseConenctionString");
		}
		ApplicationRegistryServiceProxy value = SPFarm.Local.ServiceProxies.GetValue<ApplicationRegistryServiceProxy>();
		if (value == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceProxyNotFound));
		}
		ApplicationRegistryServiceApplicationProxy value2 = value.ApplicationProxies.GetValue<ApplicationRegistryServiceApplicationProxy>(name);
		if (value2 == null)
		{
			value2 = new ApplicationRegistryServiceApplicationProxy(name, value, databaseConenctionString);
			value2.Provision();
			value2.Update();
			return value2;
		}
		throw new SPDuplicateObjectException();
	}

	public override void Provision()
	{
		base.Provision();
		base.Status = SPObjectStatus.Online;
	}

	public override void Unprovision(bool deleteData)
	{
		base.Status = SPObjectStatus.Offline;
		base.Unprovision(deleteData);
	}

	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (!(parent.IBackupRestore.GetType() != typeof(ApplicationRegistryServiceApplication)))
		{
			SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
			sPBackupRestoreObject.Information.SetParameter("SPTypeName", StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationProxyTypeName));
			sPBackupRestoreObject.Information.SetParameter("SPDescription", string.Empty);
		}
	}

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		info.SetParameter("SPName", base.Name);
		info.SetParameter("UpgradedSspId", UpgradedSspId.ToString());
		return true;
	}

	bool IBackupRestore.OnBackup(object sender, SPBackupInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation info)
	{
		info.CurrentProgress = 50;
		ApplicationRegistryServiceProxy value = SPFarm.Local.Services.GetValue<ApplicationRegistryServiceProxy>();
		if (value == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceProxyNotFound));
		}
		if (info.RestoreMethod == SPRestoreMethodType.New)
		{
			info.Rename();
			ApplicationRegistryServiceApplicationProxy value2 = value.ApplicationProxies.GetValue<ApplicationRegistryServiceApplicationProxy>(base.Name);
			if (value2 != null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceApplicationProxy_AlreadyInUse), new object[1] { base.Name }));
			}
		}
		info.ChangePersistedObjectParentId(value.Id);
		Update();
		info.CurrentProgress = 50;
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info == null || info.Parent == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_BackupRestore_CorruptedData), new object[1] { base.Name }));
		}
		ApplicationRegistryServiceDatabase applicationRegistryServiceDatabase = null;
		foreach (SPBackupRestoreObject child in info.Parent.Children)
		{
			ApplicationRegistryServiceDatabase applicationRegistryServiceDatabase2 = child.IBackupRestore as ApplicationRegistryServiceDatabase;
			if (applicationRegistryServiceDatabase2 != null)
			{
				applicationRegistryServiceDatabase = applicationRegistryServiceDatabase2;
			}
		}
		if (applicationRegistryServiceDatabase == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_BackupRestore_DbMissing), new object[2] { base.Name, base.Id }));
		}
		string parameter = info.GetParameter("UpgradedSspId");
		if (!TryParseGuid(parameter, out var guid))
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_BackupRestore_CorruptedData), new object[1] { base.Name }));
		}
		UpgradedSspId = guid;
		serviceDatabase = applicationRegistryServiceDatabase;
		Update();
		Provision();
		return true;
	}

	private static bool TryParseGuid(string token, out Guid guid)
	{
		guid = Guid.Empty;
		if (string.IsNullOrEmpty(token))
		{
			return false;
		}
		try
		{
			guid = new Guid(token);
		}
		catch (ArgumentNullException)
		{
			return false;
		}
		catch (FormatException)
		{
			return false;
		}
		catch (OverflowException)
		{
			return false;
		}
		return true;
	}
}
