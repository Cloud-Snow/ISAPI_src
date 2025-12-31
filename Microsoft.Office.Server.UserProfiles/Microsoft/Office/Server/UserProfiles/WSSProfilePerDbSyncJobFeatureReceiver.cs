using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class WSSProfilePerDbSyncJobFeatureReceiver : UserProfileContentDbJobFeatureReceiver
{
	internal override string JobName => "WSSProfilePerDbSyncJob";

	internal override Type JobType => typeof(Microsoft.Office.Server.UserProfiles.WSSProfilePerDbSyncJob);

	internal override Microsoft.Office.Server.Administration.UserProfileContentDbJobDefinition CreateJobInstance(string name, SPWebApplication webApp)
	{
		return new Microsoft.Office.Server.UserProfiles.WSSProfilePerDbSyncJob(name, webApp);
	}
}
