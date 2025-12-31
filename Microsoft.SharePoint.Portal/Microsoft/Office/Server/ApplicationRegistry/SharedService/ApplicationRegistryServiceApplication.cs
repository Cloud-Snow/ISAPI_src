using System;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.Office.Server.ApplicationRegistry.SharedService;

[Guid("EB318CFA-7907-4e17-BA95-08686B7ED49C")]
internal sealed class ApplicationRegistryServiceApplication : SPServiceApplication, IBackupRestore
{
	public const string DeprecatedMessage = "O12 Application Registry API is deprecated. Please use BusinessData.";

	[Persisted]
	private ApplicationRegistryServiceDatabase serviceDatabase;

	[Persisted]
	private bool provisioned;

	internal ApplicationRegistryServiceDatabase ServiceDatabase => serviceDatabase;

	public override string TypeName => StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeName);

	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired => 0uL;

	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanRenameOnRestore => false;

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

	public ApplicationRegistryServiceApplication()
	{
	}

	public ApplicationRegistryServiceApplication(string name, ApplicationRegistryService service)
		: base(name, service)
	{
	}

	internal static ApplicationRegistryServiceApplication Create(string name, ApplicationRegistryService service, SPDatabaseParameters parameters)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		ApplicationRegistryServiceApplication applicationRegistryServiceApplication = null;
		applicationRegistryServiceApplication = new ApplicationRegistryServiceApplication(name, service);
		applicationRegistryServiceApplication.Update();
		try
		{
			parameters.Validate(SPDatabaseValidation.CreateNew);
			SPDatabaseServiceInstance serviceInstance = parameters.EnsureServiceInstance();
			(applicationRegistryServiceApplication.serviceDatabase = new ApplicationRegistryServiceDatabase(parameters.Database, serviceInstance)).Update();
			applicationRegistryServiceApplication.Update();
			return applicationRegistryServiceApplication;
		}
		catch
		{
			if (applicationRegistryServiceApplication != null)
			{
				applicationRegistryServiceApplication.Delete();
			}
			throw;
		}
	}

	public override void Provision()
	{
		if (!base.Service.AutoProvision)
		{
			base.Service.AutoProvision = true;
			base.Service.Update();
		}
		if (!provisioned)
		{
			base.Status = SPObjectStatus.Provisioning;
			if (serviceDatabase != null)
			{
				serviceDatabase.Provision();
			}
			base.Provision();
			provisioned = true;
			base.Status = SPObjectStatus.Online;
			Update();
		}
	}

	public override void Unprovision(bool deleteData)
	{
		if (base.Service.AutoProvision && base.Service.Applications.Count == 1)
		{
			base.Service.AutoProvision = false;
			base.Service.Update();
		}
		base.Status = SPObjectStatus.Unprovisioning;
		if (deleteData && serviceDatabase != null)
		{
			serviceDatabase.Unprovision();
		}
		base.Unprovision(deleteData);
		base.Status = SPObjectStatus.Disabled;
	}

	public override void Delete()
	{
		ApplicationRegistryServiceProxy applicationRegistryServiceProxy = base.Farm.GetObject(string.Empty, base.Farm.Id, typeof(ApplicationRegistryServiceProxy)) as ApplicationRegistryServiceProxy;
		if (applicationRegistryServiceProxy == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceProxyNotFound));
		}
		ApplicationRegistryServiceApplicationProxy value = applicationRegistryServiceProxy.ApplicationProxies.GetValue<ApplicationRegistryServiceApplicationProxy>(base.Name);
		if (value != null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplication_FirstDeleteProxy), new object[1] { base.Name }));
		}
		base.Delete();
		if (serviceDatabase != null)
		{
			serviceDatabase.Delete();
			serviceDatabase = null;
		}
	}

	public override bool IsConnected(SPServiceApplicationProxy proxy)
	{
		bool result = false;
		ApplicationRegistryServiceApplicationProxy applicationRegistryServiceApplicationProxy = proxy as ApplicationRegistryServiceApplicationProxy;
		if (applicationRegistryServiceApplicationProxy != null)
		{
			result = base.Name == applicationRegistryServiceApplicationProxy.Name;
		}
		return result;
	}

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnBackup(object sender, SPBackupInformation info)
	{
		info.CurrentProgress = 50;
		return true;
	}

	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation info)
	{
		info.CurrentProgress = 100;
		return true;
	}

	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (!(parent.IBackupRestore.GetType() != typeof(ApplicationRegistryService)))
		{
			SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
			sPBackupRestoreObject.Information.SetParameter("SPTypeName", string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeName), new object[1] { base.Name }));
			sPBackupRestoreObject.Information.SetParameter("SPDescription", StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeDescription));
			if (serviceDatabase != null)
			{
				serviceDatabase.CanSelectForBackup = false;
				serviceDatabase.CanSelectForRestore = false;
				serviceDatabase.AddBackupObjects(sPBackupRestoreObject);
			}
			ApplicationRegistryServiceProxy value = SPFarm.Local.Services.GetValue<ApplicationRegistryServiceProxy>();
			if (value == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceProxyNotFound));
			}
			ApplicationRegistryServiceApplicationProxy value2 = value.ApplicationProxies.GetValue<ApplicationRegistryServiceApplicationProxy>(base.Name);
			if (value2 != null)
			{
				((IBackupRestore)value2).AddBackupObjects(sPBackupRestoreObject);
			}
		}
	}

	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation info)
	{
		info.CurrentProgress = 50;
		ApplicationRegistryService value = SPFarm.Local.Services.GetValue<ApplicationRegistryService>();
		if (value == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceNotFound));
		}
		if (info.RestoreMethod == SPRestoreMethodType.New)
		{
			info.Rename();
			ApplicationRegistryServiceApplication value2 = value.Applications.GetValue<ApplicationRegistryServiceApplication>(base.Name);
			if (value2 != null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceApplication_AlreadyInUse), new object[1] { base.Name }));
			}
		}
		info.ChangePersistedObjectParentId(value.Id);
		Update();
		info.SetParameter("ApplicationId", base.Id.ToString());
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		AttachDatabase(info, this);
		Update();
		Provision();
		info.CurrentProgress = 100;
		return true;
	}

	private static void AttachDatabase(SPRestoreInformation info, ApplicationRegistryServiceApplication application)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		bool flag = false;
		foreach (SPBackupRestoreObject child in info.Children)
		{
			ApplicationRegistryServiceDatabase applicationRegistryServiceDatabase = child.IBackupRestore as ApplicationRegistryServiceDatabase;
			if (applicationRegistryServiceDatabase != null)
			{
				if (flag)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_BackupRestore_MoreThanOneDbAssigned), new object[1] { application.Name }));
				}
				application.serviceDatabase = applicationRegistryServiceDatabase;
				flag = true;
			}
		}
		if (!flag)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_BackupRestore_NoDbAssigned), new object[1] { application.Name }));
		}
	}
}
