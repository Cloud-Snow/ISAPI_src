using System;
using System.Runtime.InteropServices;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Search.Administration;

[Guid("82A9D45A-E95F-42EC-9F70-025A61D2F9F8")]
internal sealed class SPSearchDataAccessServiceInstance : SPServiceInstance
{
	public override bool Hidden => true;

	public SPSearchDataAccessServiceInstance()
	{
	}

	public SPSearchDataAccessServiceInstance(SPServer server, SPService service)
		: this(string.Empty, server, service)
	{
	}

	public SPSearchDataAccessServiceInstance(string name, SPServer server, SPService service)
		: base(name, server, service)
	{
		if (typeof(SPSearchService) != service.GetType())
		{
			throw new ArgumentException("service");
		}
		base.Status = SPObjectStatus.Online;
	}

	public override void Provision()
	{
		if (null == SPServer.Local)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
		}
		SPSearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
		if (!(value != null) || value.Status != SPObjectStatus.Online)
		{
			base.Service.Provision();
			if (SPServer.Local != base.Server)
			{
				throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
			}
			SearchAdminUtils.InstallConnectionStrings(base.Service as SPSearchService);
			if (base.Status != SPObjectStatus.Online)
			{
				base.Provision();
			}
		}
	}

	public override void Unprovision()
	{
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
		}
		if (SPServer.Local != base.Server)
		{
			throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
		}
		if (SPSearchServiceInstance.Local == null || SPSearchServiceInstance.Local.Status == SPObjectStatus.Disabled)
		{
			new ApplicationsRegistry("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search").UnprovisionStaleApplications();
		}
		base.Unprovision();
	}

	public override void Delete()
	{
		foreach (SPServiceInstanceJobDefinition item in new SPPersistedDependencyCollection<SPServiceInstanceJobDefinition>(this))
		{
			item.Delete();
		}
		base.Delete();
	}
}
