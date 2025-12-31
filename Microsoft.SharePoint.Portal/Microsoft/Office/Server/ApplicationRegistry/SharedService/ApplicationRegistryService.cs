using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.Office.Server.ApplicationRegistry.SharedService;

[Guid("8936CEB1-6B3C-4b18-B270-A8AAAB9B5AA7")]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
internal sealed class ApplicationRegistryService : SPService, IServiceAdministration, IBackupRestore
{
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
			return StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeName);
		}
		set
		{
		}
	}

	public ApplicationRegistryService()
	{
	}

	public ApplicationRegistryService(string name, SPFarm farm)
		: base(name, farm)
	{
	}

	public Type[] GetApplicationTypes()
	{
		return new Type[0];
	}

	public SPPersistedTypeDescription GetApplicationTypeDescription(Type serviceApplicationType)
	{
		if (serviceApplicationType == null)
		{
			throw new ArgumentNullException("serviceApplicationType");
		}
		if (serviceApplicationType != typeof(ApplicationRegistryServiceApplication))
		{
			throw new NotSupportedException();
		}
		return new SPPersistedTypeDescription(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeName), StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeDescription));
	}

	public SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext)
	{
		if (provisioningContext == null)
		{
			throw new ArgumentNullException("provisioningContext");
		}
		return CreateApplication(name, serviceApplicationType, provisioningContext.IisWebServiceApplicationPool);
	}

	public SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPIisWebServiceApplicationPool appPool)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (serviceApplicationType != typeof(ApplicationRegistryServiceApplication))
		{
			throw new NotSupportedException();
		}
		ApplicationRegistryServiceApplication applicationRegistryServiceApplication = base.Farm.GetObject(name, base.Id, serviceApplicationType) as ApplicationRegistryServiceApplication;
		if (applicationRegistryServiceApplication == null)
		{
			SPDatabaseParameters parameters = SPDatabaseParameters.CreateParameters("Application_Registry_Service_DB", SPDatabaseParameterOptions.GenerateUniqueName);
			applicationRegistryServiceApplication = ApplicationRegistryServiceApplication.Create(name, this, parameters);
			applicationRegistryServiceApplication.ServiceDatabase.SetGrantAccess(appPool.GetSecurityIdentifier());
		}
		return applicationRegistryServiceApplication;
	}

	public SPServiceApplicationProxy CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplication == null)
		{
			throw new ArgumentNullException("serviceApplication");
		}
		if (serviceApplication.GetType() != typeof(ApplicationRegistryServiceApplication))
		{
			throw new NotSupportedException();
		}
		ApplicationRegistryServiceProxy value = base.Farm.ServiceProxies.GetValue<ApplicationRegistryServiceProxy>();
		if (value == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_Exception_ServiceProxyNotFound));
		}
		ApplicationRegistryServiceApplicationProxy applicationRegistryServiceApplicationProxy = value.ApplicationProxies.GetValue<ApplicationRegistryServiceApplicationProxy>(name);
		if (applicationRegistryServiceApplicationProxy == null)
		{
			applicationRegistryServiceApplicationProxy = new ApplicationRegistryServiceApplicationProxy(name, value, ((ApplicationRegistryServiceApplication)serviceApplication).ServiceDatabase);
			applicationRegistryServiceApplicationProxy.Update();
		}
		return applicationRegistryServiceApplicationProxy;
	}

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		info.SetParameter("SPName", base.Name);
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
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeName));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeDescription));
		foreach (ApplicationRegistryServiceApplication application in base.Applications)
		{
			if (!(application == null))
			{
				((IBackupRestore)application).AddBackupObjects(sPBackupRestoreObject);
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
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info != null)
		{
			info.CurrentProgress = 100;
		}
		return true;
	}
}
