using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

internal class ProfileSynchronizationUnprovisionJob : SPServerJobDefinition
{
	[Persisted]
	private Guid guidProfileSyncInstanceId;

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

	public override string DisplayName
	{
		get
		{
			if (!string.IsNullOrEmpty(base.Name))
			{
				return base.Name;
			}
			return StringResourceManager.GetString("ProfileSynchronizationServiceUnProvisionJobName");
		}
	}

	public ProfileSynchronizationUnprovisionJob()
	{
	}

	internal ProfileSynchronizationUnprovisionJob(Guid profileSyncInstanceId, string name, SPServer server)
		: base(name, server)
	{
		ULS.SendTraceTag(8775135u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileSynchronizationService is not supported");
	}

	public override void Execute(SPJobState state)
	{
		ULS.SendTraceTag(8775136u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileSynchronizationService is not supported");
	}
}
