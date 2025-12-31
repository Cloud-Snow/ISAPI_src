using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Health;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[Guid("b80a6192-56bf-452b-b34b-11a2cf05662c")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class StateService : SPService, IServiceAdministration, IBackupRestore
{
	public override string TypeName => StringResourceManager.GetString("StateServiceInstanceTypeName");

	public override string Description => StringResourceManager.GetString("StateServiceDescription");

	public override bool Hidden => true;

	bool IBackupRestore.CanRenameOnRestore
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return false;
		}
	}

	bool IBackupRestore.CanSelectForBackup
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return true;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
		}
	}

	bool IBackupRestore.CanSelectForRestore
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return true;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return 0uL;
		}
	}

	Guid IBackupRestore.Id
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return base.Id;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
			base.Id = value;
		}
	}

	string IBackupRestore.Name
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return StringResourceManager.GetString("StateServiceBackupRestoreName");
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
		}
	}

	[Obsolete("This constructor is reserved for WSS Administration infrastructure.")]
	public StateService()
	{
	}

	public StateService(string serviceName, SPFarm farm)
		: base(serviceName, farm)
	{
		ULS.SendTraceTag(946562677u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateService: this({0}, {1}) called.", serviceName, (farm == null) ? "<null>" : farm.Id.ToString());
	}

	public override void Update()
	{
		base.Update();
		StateServiceExpiredSessionJobDefinition.EnsureJob(SPFarm.Local);
		SPHealthAnalyzer.RegisterRules(Assembly.GetExecutingAssembly());
	}

	public static StateService GetService(SPFarm farm)
	{
		StateService stateService = TryGetService(farm);
		if (stateService == null)
		{
			throw new StateServiceLocalizedException("StateServiceNotFound");
		}
		return stateService;
	}

	public static StateService TryGetService(SPFarm farm)
	{
		if (farm == null)
		{
			return null;
		}
		return farm.Services.GetValue<StateService>(string.Empty);
	}

	internal bool ValidateNewServiceApplicationName(string name, ref string errorMessage)
	{
		if (base.Applications.GetValue<StateServiceApplication>(name) != null)
		{
			errorMessage = StringResourceManager.GetString("NameIsNotUnique");
			return false;
		}
		return true;
	}

	SPServiceApplication IServiceAdministration.CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext)
	{
		if (name == null)
		{
			ULS.SendTraceTag(1651323185u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateService.CreateApplication name is null.");
			throw new ArgumentNullException("name");
		}
		if (serviceApplicationType == null)
		{
			ULS.SendTraceTag(1651323186u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateService.CreateApplication service application type is null ({0}).", name);
			throw new ArgumentNullException("serviceApplicationType");
		}
		ULS.SendTraceTag(946562678u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateService.CreateApplication({0}, {1}, {2}) called.", name, serviceApplicationType.Name, (provisioningContext == null) ? "<null>" : provisioningContext.ToString());
		if (serviceApplicationType == typeof(StateServiceApplication))
		{
			StateServiceApplication stateServiceApplication = GetChild<StateServiceApplication>(name);
			if (stateServiceApplication == null)
			{
				stateServiceApplication = new StateServiceApplication(name, this);
				stateServiceApplication.Update();
				ULS.SendTraceTag(946562679u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplication.CreateApplication \"{0}\" ({1}) created on the farm.", stateServiceApplication.Name, stateServiceApplication.Id.ToString());
			}
			else
			{
				ULS.SendTraceTag(946562680u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplication.CreateApplication \"{0}\" ({1}) already exists on the farm.", stateServiceApplication.Name, stateServiceApplication.Id.ToString());
			}
			return stateServiceApplication;
		}
		ULS.SendTraceTag(1651323187u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceApplication.CreateApplication Unrecognized service application type ({0}).", name);
		throw new NotSupportedException();
	}

	SPServiceApplicationProxy IServiceAdministration.CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext)
	{
		if (name == null)
		{
			ULS.SendTraceTag(1651323188u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateService.CreateProxy name is null.");
			throw new ArgumentNullException("name");
		}
		if (serviceApplication == null)
		{
			ULS.SendTraceTag(1651323189u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateService.CreateProxy service application is null ({0}).", name);
			throw new ArgumentNullException("serviceApplication");
		}
		ULS.SendTraceTag(946562681u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateService.CreateProxy({0}, [{1}, {2}], {3}) called.", name, serviceApplication.Name, serviceApplication.Id.ToString(), (provisioningContext == null) ? "<null>" : provisioningContext.ToString());
		StateServiceProxy child = base.Farm.GetChild<StateServiceProxy>(base.Name);
		if (child == null)
		{
			ULS.SendTraceTag(1651323190u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateService.CreateProxy service application proxy is null ({0}).", name);
			throw new StateServiceLocalizedException("StateServiceNoProxy");
		}
		StateServiceApplication stateServiceApplication = serviceApplication as StateServiceApplication;
		if (stateServiceApplication != null)
		{
			StateServiceApplicationProxy stateServiceApplicationProxy = child.GetChild<StateServiceApplicationProxy>(name);
			if (stateServiceApplicationProxy == null)
			{
				stateServiceApplicationProxy = new StateServiceApplicationProxy(name, stateServiceApplication, child);
				stateServiceApplicationProxy.Update();
				ULS.SendTraceTag(946562864u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplicationProxy \"{0}\" ({1}) created on the farm.", stateServiceApplicationProxy.Name, stateServiceApplicationProxy.Id.ToString());
			}
			else
			{
				ULS.SendTraceTag(946562865u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplicationProxy \"{0}\" ({1}) already exists on the farm.", stateServiceApplicationProxy.Name, stateServiceApplicationProxy.Id.ToString());
			}
			return stateServiceApplicationProxy;
		}
		ULS.SendTraceTag(1651323191u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceApplication.CreateProxy Unrecognized service application type ({0}).", name);
		throw new NotSupportedException();
	}

	SPPersistedTypeDescription IServiceAdministration.GetApplicationTypeDescription(Type serviceApplicationType)
	{
		if (serviceApplicationType == typeof(StateServiceApplication))
		{
			return StateServiceApplication.GetTypeDescription();
		}
		ULS.SendTraceTag(1651323192u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceApplication.GetApplicationTypeDescription Unrecognized service application type.");
		throw new NotSupportedException();
	}

	Type[] IServiceAdministration.GetApplicationTypes()
	{
		return new Type[1] { typeof(StateServiceApplication) };
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", StringResourceManager.GetString("StateServiceBackupRestoreType"));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", StringResourceManager.GetString("StateServiceBackupRestoreDescription"));
		foreach (SPServiceApplication application in base.Applications)
		{
			if (application is IBackupRestore backupRestore)
			{
				backupRestore.AddBackupObjects(sPBackupRestoreObject);
			}
		}
		foreach (StateDatabase item in new SPPersistedTypeCollection<StateDatabase>(base.Farm))
		{
			if (item.ServiceApplication == null)
			{
				item.AddBackupObjects(sPBackupRestoreObject);
			}
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnBackup(object sender, SPBackupInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}
}
