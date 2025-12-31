using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[Guid("82570C95-FEF0-4e87-AEEB-2BFE88E53FB5")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class StateServiceProxy : SPServiceProxy, IBackupRestore
{
	private StateService m_Service;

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
			return StringResourceManager.GetString("StateServiceBackupRestoreProxyName");
		}
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
		}
	}

	[Obsolete("This constructor is reserved for WSS Administration infrastructure.")]
	public StateServiceProxy()
	{
	}

	public StateServiceProxy(string name, SPFarm farm)
		: base(name, farm)
	{
		ULSCat msoulscat_stateservice = ULSCat.msoulscat_stateservice;
		object[] array = new object[2] { name, null };
		object obj;
		if (farm != null)
		{
			_ = farm.Id;
			obj = farm.Id.ToString();
		}
		else
		{
			obj = "<null>";
		}
		array[1] = obj;
		ULS.SendTraceTag(946562932u, msoulscat_stateservice, ULSTraceLevel.High, "StateServiceProxy({0}, {1}) called.", array);
	}

	public static StateServiceProxy GetServiceProxy(SPFarm farm)
	{
		StateServiceProxy stateServiceProxy = TryGetServiceProxy(farm);
		if (stateServiceProxy == null)
		{
			throw new UnsupportedFeatureException(StringResourceManager.GetString("StateServiceNoProxy"));
		}
		return stateServiceProxy;
	}

	public static StateServiceProxy TryGetServiceProxy(SPFarm farm)
	{
		if (farm == null)
		{
			return null;
		}
		return farm.ServiceProxies.GetValue<StateServiceProxy>(string.Empty);
	}

	internal StateService GetService()
	{
		if (m_Service == null)
		{
			m_Service = base.Farm.GetChild<StateService>(base.Name);
		}
		return m_Service;
	}

	internal bool ValidateNewServiceApplicationProxyName(string name, ref string errorMessage)
	{
		if (ApplicationProxies.GetValue<StateServiceApplicationProxy>(name) != null)
		{
			errorMessage = StringResourceManager.GetString("NameIsNotUnique");
			return false;
		}
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", StringResourceManager.GetString("StateServiceBackupRestoreProxyType"));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", string.Empty);
		foreach (SPServiceApplicationProxy applicationProxy in ApplicationProxies)
		{
			if (applicationProxy is IBackupRestore backupRestore)
			{
				backupRestore.AddBackupObjects(sPBackupRestoreObject);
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
