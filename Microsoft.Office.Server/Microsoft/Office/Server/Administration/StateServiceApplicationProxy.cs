using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[Guid("CB4E7119-E780-4747-B2DA-4F99CAB4C884")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class StateServiceApplicationProxy : SPServiceApplicationProxy, IBackupRestore
{
	[Persisted]
	private Guid _applicationId;

	public override string TypeName => StringResourceManager.GetString("StateServiceApplicationProxyName");

	public string ApplicationName
	{
		get
		{
			StateServiceApplication serviceApplication = GetServiceApplication();
			if (!(serviceApplication == null))
			{
				return serviceApplication.Name;
			}
			return string.Empty;
		}
	}

	public string ApplicationId
	{
		get
		{
			StateServiceApplication serviceApplication = GetServiceApplication();
			if (!(serviceApplication == null))
			{
				return serviceApplication.Id.ToString();
			}
			return string.Empty;
		}
	}

	public bool CanIssueNewSession
	{
		get
		{
			StateServiceApplication serviceApplication = GetServiceApplication();
			if (!(serviceApplication == null))
			{
				return serviceApplication.CanIssueNewSession;
			}
			return false;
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

	[Obsolete("This constructor is reserved for WSS Administration infrastructure.")]
	public StateServiceApplicationProxy()
	{
	}

	public StateServiceApplicationProxy(string serviceProxyName, StateServiceApplication application, StateServiceProxy proxy)
		: base(serviceProxyName, proxy)
	{
		if (application == null)
		{
			ULS.SendTraceTag(1664446840u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceApplicationProxy.StateServiceApplicationProxy() application not specified.");
			throw new ArgumentNullException("application");
		}
		_applicationId = application.Id;
		ULS.SendTraceTag(1651323238u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplicationProxy.StateServiceApplicationProxy() ({0})", (application == null || application.Name == null) ? "<null>" : application.Name);
	}

	internal static SPPersistedTypeDescription GetTypeDescription()
	{
		return new SPPersistedTypeDescription(StringResourceManager.GetString("StateServiceApplicationProxyName"), StringResourceManager.GetString("StateServiceApplicationProxyDescription"));
	}

	internal static StateServiceApplicationProxy GetDefaultProxy()
	{
		SPServiceContext current = SPServiceContext.Current;
		StateServiceApplicationProxy stateServiceApplicationProxy = null;
		if (current != null)
		{
			stateServiceApplicationProxy = current.GetDefaultProxy(typeof(StateServiceApplicationProxy)) as StateServiceApplicationProxy;
		}
		if (stateServiceApplicationProxy == null)
		{
			ULS.SendTraceTag(946562873u, ULSCat.msoulscat_stateservice, ULSTraceLevel.High, "StateServiceApplicationProxy.GetDefaultProxy() called but could not find a proxy to return.");
			if (ULS.ShouldTrace(ULSCat.msoulscat_stateservice, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(946562931u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Verbose, new StackTrace().ToString());
			}
		}
		return stateServiceApplicationProxy;
	}

	internal static IEnumerable<StateServiceApplicationProxy> GetAllProxies()
	{
		SPServiceContext context = SPServiceContext.Current;
		if (context != null)
		{
			foreach (SPServiceApplicationProxy proxy in context.GetProxies(typeof(StateServiceApplicationProxy)))
			{
				yield return (StateServiceApplicationProxy)proxy;
			}
			yield break;
		}
		ULS.SendTraceTag(1651323239u, ULSCat.msoulscat_stateservice, ULSTraceLevel.Medium, "StateServiceApplicationProxy.GetAllProxies() called but no context exists.");
	}

	internal StateServiceProxy GetServiceProxy()
	{
		return (StateServiceProxy)base.Parent;
	}

	internal StateServiceApplication GetServiceApplication()
	{
		SPPersistedObject sPPersistedObject = base.Farm.GetObject(_applicationId);
		return sPPersistedObject as StateServiceApplication;
	}

	internal StateDatabase GetLoadBalancedDB(string key)
	{
		StateServiceApplication serviceApplication = GetServiceApplication();
		if (!(serviceApplication == null))
		{
			return serviceApplication.GetLoadBalancedDB(key);
		}
		return null;
	}

	internal StateDatabase GetDatabaseForId(Guid dbGuid)
	{
		StateServiceApplication serviceApplication = GetServiceApplication();
		if (!(serviceApplication == null))
		{
			return serviceApplication.GetDatabaseForId(dbGuid);
		}
		return null;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (!(parent.IBackupRestore.GetType() != typeof(StateServiceProxy)))
		{
			SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
			sPBackupRestoreObject.Information.SetParameter("SPTypeName", StringResourceManager.GetString("StateServiceBackupRestoreApplicationProxyType"));
			sPBackupRestoreObject.Information.SetParameter("SPDescription", string.Empty);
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
		Guid id = StateServiceProxy.GetServiceProxy(SPFarm.Local).Id;
		StateServiceApplicationProxy stateServiceApplicationProxy = args.Self.IBackupRestore as StateServiceApplicationProxy;
		StateServiceApplicationProxy stateServiceApplicationProxy2 = SPFarm.Local.GetObject(stateServiceApplicationProxy.Id) as StateServiceApplicationProxy;
		if (stateServiceApplicationProxy2 == null)
		{
			stateServiceApplicationProxy2 = SPFarm.Local.GetObject(stateServiceApplicationProxy.Name, id, typeof(StateServiceApplicationProxy)) as StateServiceApplicationProxy;
		}
		if (stateServiceApplicationProxy2 == null)
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, StringResourceManager.GetString("StateServiceBackupRestoreObjectCreated"));
			args.ChangePersistedObjectParentId(id);
			stateServiceApplicationProxy.Update();
		}
		else if (args.RestoreMethod == SPRestoreMethodType.New)
		{
			args.FailureMessage = StringResourceManager.GetString("StateServiceBackupRestoreObjectExists");
		}
		else
		{
			args.Log(SPBackupRestoreLogSeverity.Verbose, StringResourceManager.GetString("StateServiceBackupRestoreObjectOverwrite"));
			args.MergeSPPersistedObjectState(stateServiceApplicationProxy2);
			stateServiceApplicationProxy2.Update();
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
