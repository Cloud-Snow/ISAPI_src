using System;
using System.ServiceModel;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.Cache;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfilePropertyService : Microsoft.Office.Server.UserProfiles.IProfilePropertyService
{
	public Microsoft.Office.Server.UserProfiles.ProfilePropertyData GetProfileProperties()
	{
		using (new SPMonitoredScope("ProfilePropertyService.GetProfileProperties"))
		{
			ULS.SendTraceTag(2402177u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileProperty_WCFLogging :: Begin ProfilePropertyService.GetProfileProperties");
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = (Microsoft.Office.Server.Administration.UserProfileApplication)SPIisWebServiceApplication.Current;
			if (userProfileApplication == null)
			{
				Microsoft.Office.Server.UserProfiles.Cache.UnknownFault detail = new Microsoft.Office.Server.UserProfiles.Cache.UnknownFault("There is no default user profile application installed on this server");
				throw new FaultException<Microsoft.Office.Server.UserProfiles.Cache.UnknownFault>(detail);
			}
			try
			{
				ULS.SendTraceTag(2402178u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileProperty_WCFLogging :: ProfilePropertyService.GetProfileProperties - Call userProfileApplication.GetProperties");
				return userProfileApplication.GetProperties();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1701326965u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileProperty_WCFLogging :: ProfilePropertyService.GetProfileProperties Exception: {0}", ex);
				Microsoft.Office.Server.UserProfiles.Cache.UnknownFault detail2 = new Microsoft.Office.Server.UserProfiles.Cache.UnknownFault("Unknown error occured");
				throw new FaultException<Microsoft.Office.Server.UserProfiles.Cache.UnknownFault>(detail2);
			}
		}
	}
}
