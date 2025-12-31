using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Search.Administration;

[Guid("7F18907C-3669-4420-9C9D-CDDA2E52DA3C")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPSearchJobDefinition : SPJobDefinition
{
	private static readonly string BasicCreationScheduleString = "every 5 minutes between 0 and 59";

	private static readonly string FarmCreationScheduleString = "hourly at {0}";

	private static readonly string SPSearchJobDefinitionInstanceName = StringResourceManager.GetInvariantCultureString(LocStringId.SPSearchService_ServerJob_Title);

	private static readonly double DefaultStandaloneStartupDelayInMinutes = 5.0;

	[Persisted]
	private DateTime startDateTime;

	internal static string CreationScheduleString
	{
		get
		{
			if (SPServer.LocalServerRole == SPServerRole.SingleServer)
			{
				ULS.SendTraceTag(7905438u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
				return BasicCreationScheduleString;
			}
			return string.Format(CultureInfo.InvariantCulture, FarmCreationScheduleString, new object[1] { DateTime.Now.AddMinutes(10.0).Minute });
		}
	}

	public override string DisplayName => StringResourceManager.GetString(LocStringId.SPSearchService_ServerJob_Title);

	public override string Description => StringResourceManager.GetString(LocStringId.SPSearchJobDefinition_Description);

	public SPSearchJobDefinition()
	{
	}

	internal SPSearchJobDefinition(SPSchedule schedule)
		: base(SPSearchJobDefinitionInstanceName, SPSearchService.GetService(SPFarm.Local), null, SPJobLockType.None)
	{
		if (schedule == null)
		{
			schedule = SPSchedule.FromString(CreationScheduleString);
		}
		base.Schedule = schedule;
		if (SPServer.LocalServerRole != SPServerRole.SingleServer)
		{
			return;
		}
		ULS.SendTraceTag(7905439u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
		startDateTime = DateTime.Now.AddMinutes(DefaultStandaloneStartupDelayInMinutes);
		using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search\\Global", RegistryKeyPermissionCheck.ReadSubTree);
		if (registryKey == null)
		{
			return;
		}
		try
		{
			if (registryKey.GetValueKind("StandaloneStartupDelayInMinutes") == RegistryValueKind.DWord && registryKey.GetValue("StandaloneStartupDelayInMinutes", -1, RegistryValueOptions.DoNotExpandEnvironmentNames) is int num)
			{
				if (num == 0)
				{
					startDateTime = DateTime.MinValue;
				}
				else if (num > 0 && num <= 1440)
				{
					startDateTime = DateTime.Now.AddMinutes(num);
				}
			}
		}
		catch (IOException)
		{
		}
	}

	public override void Provision()
	{
		if (base.IsDisabled)
		{
			base.IsDisabled = false;
			Update();
		}
	}

	public override void Unprovision()
	{
		if (!base.IsDisabled)
		{
			base.IsDisabled = true;
			Update();
		}
	}

	public override void Execute(Guid targetInstanceId)
	{
		if (SearchAdminUtils.IsPostSetupConfigurationRunning())
		{
			return;
		}
		if (startDateTime > DateTime.MinValue)
		{
			if (startDateTime > DateTime.Now.AddMinutes(2.0))
			{
				return;
			}
			startDateTime = DateTime.MinValue;
			Update();
		}
		if (!base.IsDisabled && base.Service.Status == SPObjectStatus.Online && base.Status == SPObjectStatus.Online)
		{
			UpdateProgress(0);
			base.Service.Provision();
			UpdateProgress(25);
			SPServiceInstance sPServiceInstance = SPServer.Local.ServiceInstances.GetValue<SPSearchDataAccessServiceInstance>();
			if (null == sPServiceInstance)
			{
				sPServiceInstance = new SPSearchDataAccessServiceInstance(SPServer.Local, base.Service);
				sPServiceInstance.Update(ensure: true);
			}
			sPServiceInstance.Provision();
			UpdateProgress(50);
			sPServiceInstance = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
			if (null != sPServiceInstance && sPServiceInstance.Status == SPObjectStatus.Online)
			{
				((SPSearchServiceInstance)sPServiceInstance).Synchronize(installGathererApplication: false);
			}
			UpdateProgress(100);
		}
	}

	internal static SPSearchJobDefinition GetSearchJobDefinition(SPSearchService service)
	{
		return service.JobDefinitions.GetValue<SPSearchJobDefinition>(SPSearchJobDefinitionInstanceName);
	}

	internal static void ProvisionJob()
	{
		SPSearchService service = SPSearchService.GetService(null);
		SPSearchJobDefinition searchJobDefinition = GetSearchJobDefinition(service);
		if (null == searchJobDefinition)
		{
			searchJobDefinition = new SPSearchJobDefinition(null);
			searchJobDefinition.Update(ensure: true);
		}
		else
		{
			searchJobDefinition.Provision();
		}
	}
}
