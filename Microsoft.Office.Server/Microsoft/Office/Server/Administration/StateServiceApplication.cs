using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[Guid("58809b69-f856-44a7-88fb-780d53c07a77")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class StateServiceApplication : SPServiceApplication, IBackupRestore
{
	public override string TypeName => StringResourceManager.GetString("StateServiceApplicationName");

	public StateDatabaseCollection Databases => new StateDatabaseCollection(this);

	public bool CanIssueNewSession
	{
		get
		{
			StateDatabaseCollection databases = Databases;
			StateDatabase[] weightedDatabases = databases.WeightedDatabases;
			return weightedDatabases.Length > 0;
		}
	}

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
			return false;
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
			return false;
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
			return base.Name;
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
			base.Name = value;
		}
	}

	[Obsolete("This method is reserved for SharePoint adminstration only.")]
	public StateServiceApplication()
	{
	}

	public StateServiceApplication(string name, StateService service)
		: base(name, service)
	{
		if (service == null)
		{
			ULS.SendTraceTag(1651323193u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceApplication.StateServiceApplication() No service specified ({0})", name);
			throw new ArgumentNullException("service");
		}
		StateService stateService = StateService.TryGetService(base.Farm);
		ULS.SendTraceTag(946562866u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplication: Created with name \"{0}\" (service is local:{1}).", name, stateService == service);
		base.Status = SPObjectStatus.Online;
		service.AutoProvision = true;
		service.Update();
	}

	internal static SPPersistedTypeDescription GetTypeDescription()
	{
		return new SPPersistedTypeDescription(StringResourceManager.GetString("StateServiceApplicationName"), StringResourceManager.GetString("StateServiceApplicationDescription"));
	}

	internal void ReGrantDefaultServiceAccess()
	{
		OnDependentProcessIdentityChanged();
	}

	public override bool IsConnected(SPServiceApplicationProxy proxy)
	{
		StateServiceApplicationProxy stateServiceApplicationProxy = proxy as StateServiceApplicationProxy;
		if (stateServiceApplicationProxy != null)
		{
			return stateServiceApplicationProxy.GetServiceApplication() == this;
		}
		return false;
	}

	internal IEnumerable<SecurityIdentifier> GetAdminProcessIdentities()
	{
		HashSet<SecurityIdentifier> adminProcessIdentities = new HashSet<SecurityIdentifier>();
		SPWebService adminWebService = SPWebService.AdministrationService;
		if (adminWebService != null)
		{
			foreach (SPApplicationPool applicationPool in adminWebService.ApplicationPools)
			{
				SecurityIdentifier currentSecurityIdentifier = applicationPool.CurrentSecurityIdentifier;
				if (currentSecurityIdentifier != null && !adminProcessIdentities.Contains(currentSecurityIdentifier))
				{
					adminProcessIdentities.Add(currentSecurityIdentifier);
				}
			}
		}
		foreach (SecurityIdentifier item in adminProcessIdentities)
		{
			yield return item;
		}
	}

	protected override void OnDependentProcessIdentityChanged()
	{
		ULS.SendTraceTag(946562867u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceApplication.OnDependentProcessIdentityChanged(): {0} ({1}) [{2} databases]", base.Name, base.Id, Databases.Count);
		base.OnDependentProcessIdentityChanged();
		GrantAccessInternal(GetDependentProcessIdentities(), StateDatabase.PermissionsType.WSS_Content_Application_Pools);
		GrantAccessInternal(GetAdminProcessIdentities(), StateDatabase.PermissionsType.SPDataAccess);
	}

	private void GrantAccessInternal(IEnumerable<SecurityIdentifier> securityIdentifiers, StateDatabase.PermissionsType permissionType)
	{
		if (securityIdentifiers != null)
		{
			foreach (StateDatabase database in Databases)
			{
				database.GrantAccessInternal(securityIdentifiers, permissionType);
			}
			return;
		}
		ULS.SendTraceTag(1651323233u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Verbose, "StateServiceApplication.GrantAccessInternal(): No security identifiers available.");
	}

	private void ThrowIfNonFarmAdministrator()
	{
		if (!base.Farm.CurrentUserIsAdministrator())
		{
			ULS.SendTraceTag(1651323234u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Verbose, "StateServiceApplication.ThrowIfNonFarmAdministrator ({0}): Attempting to access farm admin restricted mode.", base.Name);
			throw new SecurityException();
		}
	}

	public override void Provision()
	{
		ThrowIfNonFarmAdministrator();
		ULS.SendTraceTag(946562868u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplication.Provision() called ({0} [{1}]).", base.Name, base.Id.ToString());
		if (Databases.Count == 0)
		{
			SPDatabaseParameters databaseParameters = SPDatabaseParameters.CreateParameters("StateService", SPDatabaseParameterOptions.GenerateUniqueName);
			Databases.CreateAndAdd(databaseParameters);
		}
		else
		{
			ULS.SendTraceTag(946562869u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplication.Provision() is not creating a new database since it already has at least one.");
		}
		if (!base.Service.AutoProvision)
		{
			base.Service.AutoProvision = true;
			base.Service.Update();
		}
		base.Provision();
	}

	public override void Unprovision(bool delete)
	{
		ThrowIfNonFarmAdministrator();
		ULS.SendTraceTag(1651323235u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplication.Unprovision() called ({0} [{1}]).", base.Name, base.Id.ToString());
		base.Unprovision(delete);
		StateDatabase[] array = Databases.ToArray();
		StateDatabase[] array2 = array;
		foreach (StateDatabase stateDatabase in array2)
		{
			stateDatabase.ServiceApplication = null;
			if (delete)
			{
				stateDatabase.Unprovision();
			}
			stateDatabase.Delete();
		}
		if (base.Service.AutoProvision && base.Service.Applications.Count == 1)
		{
			base.Service.AutoProvision = false;
			base.Service.Update();
		}
		base.Status = SPObjectStatus.Online;
		Update();
	}

	internal StateDatabase GetLoadBalancedDB(string key)
	{
		StateDatabase[] weightedDatabases = Databases.WeightedDatabases;
		if (weightedDatabases == null || weightedDatabases.Length < 1)
		{
			ULS.SendTraceTag(946562871u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplication: GetLoadBalancedDB() failed due to no weighted databases.");
			return null;
		}
		return weightedDatabases[Math.Abs(key.GetHashCode()) % weightedDatabases.Length];
	}

	internal StateDatabase GetDatabaseForId(Guid dbGuid)
	{
		foreach (StateDatabase database in Databases)
		{
			if (database.Id == dbGuid)
			{
				return database;
			}
		}
		ULS.SendTraceTag(1651323237u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Verbose, "StateServiceApplication.GetDatabaseForId() Guid not found ({0})", dbGuid.ToString("D", CultureInfo.InvariantCulture));
		return null;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent.IBackupRestore.GetType() != typeof(StateService))
		{
			return;
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", StringResourceManager.GetString("StateServiceBackupRestoreApplicationType"));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", string.Empty);
		foreach (StateDatabase database in Databases)
		{
			database.AddBackupObjects(sPBackupRestoreObject);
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
		args.CurrentProgress = 50;
		Guid id = StateService.GetService(SPFarm.Local).Id;
		StateServiceApplication stateServiceApplication = args.Self.IBackupRestore as StateServiceApplication;
		StateServiceApplication stateServiceApplication2 = SPFarm.Local.GetObject(stateServiceApplication.Id) as StateServiceApplication;
		if (stateServiceApplication2 == null)
		{
			stateServiceApplication2 = SPFarm.Local.GetObject(stateServiceApplication.Name, id, typeof(StateServiceApplication)) as StateServiceApplication;
		}
		if (stateServiceApplication2 == null)
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, StringResourceManager.GetString("StateServiceBackupRestoreObjectCreated"));
			args.ChangePersistedObjectParentId(id);
			stateServiceApplication.Update();
		}
		else if (args.RestoreMethod == SPRestoreMethodType.New)
		{
			args.FailureMessage = StringResourceManager.GetString("StateServiceBackupRestoreObjectExists");
		}
		else
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, StringResourceManager.GetString("StateServiceBackupRestoreObjectOverwrite"));
			args.MergeSPPersistedObjectState(stateServiceApplication2);
			stateServiceApplication2.Update();
		}
		args.CurrentProgress = 100;
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation args)
	{
		return true;
	}
}
