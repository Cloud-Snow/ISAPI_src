using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

internal class ProfileSynchronizationSetupJob : SPServerJobDefinition
{
	[Persisted]
	private Guid userProfileApplicationId;

	[Persisted]
	private Guid guidProfileSyncInstanceId;

	[Persisted]
	private bool profileSyncSetupRunning;

	internal Guid UserProfileApplicationId
	{
		get
		{
			return userProfileApplicationId;
		}
		private set
		{
			userProfileApplicationId = value;
		}
	}

	internal Guid SyncServiceInstanceId
	{
		get
		{
			return guidProfileSyncInstanceId;
		}
		set
		{
			guidProfileSyncInstanceId = value;
		}
	}

	internal bool ProfileSyncSetupRunning
	{
		get
		{
			return profileSyncSetupRunning;
		}
		private set
		{
			profileSyncSetupRunning = value;
		}
	}

	public override string DisplayName
	{
		get
		{
			if (!string.IsNullOrEmpty(base.Name))
			{
				return base.Name;
			}
			return StringResourceManager.GetString("ProfileSynchronizationServiceProvisionJobName");
		}
	}

	public ProfileSynchronizationSetupJob()
	{
	}

	internal ProfileSynchronizationSetupJob(Microsoft.Office.Server.Administration.UserProfileApplication application, string name, SPServer server)
		: base(name, server)
	{
		ULS.SendTraceTag(8775133u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileSynchronizationService is not supported");
	}

	public override void Execute(SPJobState state)
	{
		ULS.SendTraceTag(8775134u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileSynchronizationService is not supported");
	}
}
