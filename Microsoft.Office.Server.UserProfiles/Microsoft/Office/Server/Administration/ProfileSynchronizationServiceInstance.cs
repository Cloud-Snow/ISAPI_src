using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceProcess;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[Guid("EDA16523-B9FD-46d5-8E51-12CDC7F41B16")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class ProfileSynchronizationServiceInstance : SPWindowsServiceInstance
{
	private const string ProfileSynchronizationServiceExeName = "FIMSynchronizationService.exe";

	private const string FIMServiceName = "FIMService";

	private const string FIMSyncServiceName = "FIMSynchronizationService";

	private const string PSCAssemblyName = "psconfig";

	private const string PSCUIAssemblyName = "psconfigUI";

	internal static readonly string SettingsPage = SPUtility.LAYOUTS_LATESTVERSION + "ProfileSynchronizationServiceProvisionPage.aspx";

	[Persisted]
	private bool isProvisioned;

	[Persisted]
	private Guid userProfileApplicationGuid;

	public override string Description => StringResourceManager.GetString("ProfileSynchronizationServiceDescription");

	public override string TypeName => "NotSupportedSynchService";

	public override string DisplayName => "NotSupportedSynchService";

	public override bool Hidden => true;

	public bool IsProvisioned
	{
		get
		{
			return isProvisioned;
		}
		set
		{
			ULS.SendTraceTag(8775130u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "IsProvisioned is being set to false, since the provisioning of the Profile Synchronization Service is not supported.");
			isProvisioned = false;
		}
	}

	public Guid UserProfileApplicationGuid
	{
		get
		{
			return userProfileApplicationGuid;
		}
		set
		{
			userProfileApplicationGuid = value;
		}
	}

	protected override bool ProvisionUpdateStatus => false;

	public override SPActionLink ProvisionLink
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			if (base.Status == SPObjectStatus.Disabled)
			{
				return null;
			}
			return null;
		}
	}

	public override SPActionLink UnprovisionLink => null;

	public ProfileSynchronizationServiceInstance()
	{
	}

	public ProfileSynchronizationServiceInstance(string name, SPServer server, Microsoft.Office.Server.Administration.ProfileSynchronizationService service)
		: base(name, server, service)
	{
	}

	public override void Provision()
	{
		ULS.SendTraceTag(8775131u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Provisioning of the Profile Synchronization Service is not supported.");
		throw new NotSupportedException();
	}

	public override void Unprovision()
	{
		ULS.SendTraceTag(8775132u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unprovisioning of the Profile Synchronization Service is not supported.");
		throw new NotSupportedException();
	}

	internal static void EnableFIMService()
	{
		SPWindowsServiceInstance.Enable("FIMService", autoStart: true);
	}

	internal static void DisableFIMService()
	{
		SPWindowsServiceInstance.Disable("FIMService");
	}

	private Microsoft.Office.Server.Administration.UserProfileApplication GetUserProfileApplication()
	{
		string text = UserProfileApplicationGuid.ToString();
		Microsoft.Office.Server.Administration.UserProfileApplication result = null;
		Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
		if (null != value && !string.IsNullOrEmpty(text))
		{
			Guid guid = new Guid(text);
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in value.Applications)
			{
				if (guid == application.Id)
				{
					result = application;
					break;
				}
			}
		}
		return result;
	}

	internal void WaitUntilStarted()
	{
		using (ServiceController controller = new ServiceController(base.Service.Name))
		{
			using ServiceController controller2 = new ServiceController("FIMService");
			for (int i = 0; i < 1000; i = checked(i + 1))
			{
				if (IsStarted(controller) && IsStarted(controller2))
				{
					return;
				}
				Thread.Sleep(100);
			}
		}
		throw new System.TimeoutException();
	}

	private static bool IsStarted(ServiceController controller)
	{
		controller.Refresh();
		return controller.Status switch
		{
			ServiceControllerStatus.Running => true, 
			ServiceControllerStatus.StartPending => false, 
			_ => throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, "Service {0}  went unexpectedly to a {1} state." + controller.ServiceName, new object[1] { controller.Status })), 
		};
	}
}
