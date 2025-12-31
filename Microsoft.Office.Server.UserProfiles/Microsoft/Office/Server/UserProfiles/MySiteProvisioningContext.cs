using System;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SiteProvisioning;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Serializable]
internal class MySiteProvisioningContext : Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext, ISerializable
{
	internal Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.SQMResult SQMResult = Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.SQMResult.Failure;

	internal UserProfile Profile { get; set; }

	internal MySiteProvisioningContext(SPSite rootSite, SPContentDatabase contentDatabase, int retryCount, int lcid, UserProfile profile)
		: base(rootSite, contentDatabase, retryCount, lcid)
	{
		Profile = profile;
	}

	public MySiteProvisioningContext(UserProfile profile)
	{
		Profile = profile;
	}

	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
	}

	public MySiteProvisioningContext(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		SPSite site = context.Context as SPSite;
		using SPMonitoredScope scope = new SPMonitoredScope("SiteInstantiationJob:GetUserProfileHelper", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter());
		try
		{
			UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.GetContext(site));
			Profile = userProfileManager.GetUserProfile(base.Owner, doNotResolveToMasterAccount: false, loadFullProfile: true);
			ULS.PerfmonSet(PCID.MySiteGetUserProfile, Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetExecutionTime(scope));
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7898830u, ULSCat.msoulscat_SiteProvisioning, ex);
			throw;
		}
	}
}
