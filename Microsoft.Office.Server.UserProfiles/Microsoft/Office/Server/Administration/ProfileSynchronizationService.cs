using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[Guid("B888B77F-BF12-4039-9BF9-2B2738357F5F")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class ProfileSynchronizationService : SPWindowsService
{
	public override string TypeName => "NotSupportedSyncService";

	public override string DisplayName => "NotSupportedSyncService";

	public override bool Hidden => true;

	public ProfileSynchronizationService()
	{
	}

	public ProfileSynchronizationService(string name, SPFarm farm)
		: base(name, farm)
	{
		if (null == farm.TimerService || null == farm.TimerService.ProcessIdentity)
		{
			throw new UserProfileException("ProfileSynchronizationService - Could not find TimerService or TimerService Identity.");
		}
		SPProcessIdentity processIdentity = farm.TimerService.ProcessIdentity;
		base.ProcessIdentity.ManagedAccount = processIdentity.ManagedAccount;
		base.ProcessIdentity.CurrentIdentityType = processIdentity.CurrentIdentityType;
	}

	public override void UpdateCredentials(string formerUsername)
	{
		OnCredentialsChange(formerUsername);
	}

	protected override void OnPasswordChange(SPManagedAccount.EventType eventType)
	{
		OnCredentialsChange(string.Empty);
	}

	internal static void OnCredentialsChange(string formerUsername)
	{
		try
		{
			if (!string.IsNullOrEmpty(formerUsername))
			{
				ULS.SendTraceTag(1731277624u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "OnCredentialsChange: called on Profile Synchronization Service with formerUsername: {0}", formerUsername);
			}
			else
			{
				ULS.SendTraceTag(1731277625u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "OnCredentialsChange: called on Profile Synchronization Service for password only change");
			}
			foreach (SPService service in SPFarm.Local.Services)
			{
				Microsoft.Office.Server.Administration.ProfileSynchronizationService profileSynchronizationService = service as Microsoft.Office.Server.Administration.ProfileSynchronizationService;
				if (!(profileSynchronizationService != null))
				{
					continue;
				}
				foreach (Microsoft.Office.Server.Administration.ProfileSynchronizationServiceInstance instance in profileSynchronizationService.Instances)
				{
					ULS.SendTraceTag(1731277665u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "OnCredentialsChange: found Profile Synchronization Service instance : {0}", instance.Name);
					if (instance.UserProfileApplicationGuid == Guid.Empty)
					{
						continue;
					}
					if (instance.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(1731688822u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OnCredentialsChange: Profile Synchronization Service instance {0} is not online yet: once online, please manually stop and restart the service if your password has changed.", instance.Name);
						continue;
					}
					Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = SPFarm.Local.GetObject(instance.UserProfileApplicationGuid) as Microsoft.Office.Server.Administration.UserProfileApplication;
					if (userProfileApplication != null)
					{
						ULS.SendTraceTag(1731277666u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "OnCredentialsChange: found associated User Profile Application : {0}", userProfileApplication.Name);
						try
						{
							ULS.SendTraceTag(1731277667u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "OnCredentialsChange: found ILMUserName : {0}. Ready to ResetSynchronizationMachine.", userProfileApplication.ILMUserName);
							userProfileApplication.ResetSynchronizationMachine();
							ULS.SendTraceTag(1731277668u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, StringResourceManager.GetString(LocStringId.UserProfileApplication_ProfileSynchronizationCredentialChange));
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1731277669u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Failed to ResetSynchronizationMachine for User Profile Application {0}, Exception: {1}", userProfileApplication.Name, ex);
						}
					}
				}
			}
			ULS.SendTraceTag(1731277670u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "OnCredentialsChange: exiting...");
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1731688823u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OnCredentialsChange: exiting... Exception: {0}", ex2);
		}
	}
}
