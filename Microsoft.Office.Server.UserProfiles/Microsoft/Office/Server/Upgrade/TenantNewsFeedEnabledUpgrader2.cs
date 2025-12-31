using System;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class TenantNewsFeedEnabledUpgrader2 : Microsoft.Office.Server.Upgrade.UserProfileApplicationAction
{
	public override string Description => "UserProfileApplication upgrade action to enable promoting the NewsFeed Enabled setting in the database.";

	public override void Upgrade()
	{
		Version value = new Version("14.1.1.0");
		if (((SPPersistedObjectSequence)base.SPSequence).SchemaVersion.CompareTo(value) < 0)
		{
			string key = "UseNewsFeedEnabledSetting";
			if (!SPFarm.Local.Properties.ContainsKey(key))
			{
				Microsoft.Office.Server.Administration.ProfileDatabase profileDatabase = base.UserProfileApplication.ProfileDatabase;
				profileDatabase.PromoteNewsFeedEnabledSetting = true;
				profileDatabase.Update();
			}
		}
	}
}
