using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.ActivityFeed;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("15.0.9.0")]
internal class TenantsNewsFeedEnabledUpgrader2 : Microsoft.Office.Server.Upgrade.ProfileDatabaseAction
{
	public override string Description => "Updates the NewsFeedEnabled column based on the current state of the Activity Gatherer Job.";

	public override void Upgrade()
	{
		if (!base.ProfileDatabase.PromoteNewsFeedEnabledSetting)
		{
			return;
		}
		SPJobDefinition job = base.UserProfileApplication.GetJob<Microsoft.Office.Server.ActivityFeed.ActivityFeedUPAJob>();
		if (job != null)
		{
			if (!job.IsDisabled)
			{
				bool skipDefaultPartition = SPServiceApplicationUtilities.GetPartitionOptions(base.UserProfileApplication) != SPPartitionOptions.UnPartitioned;
				EnableNewsFeed(skipDefaultPartition);
			}
			else
			{
				job.IsDisabled = false;
				job.Update();
			}
		}
		Microsoft.Office.Server.Administration.ProfileDatabase profileDatabase = base.ProfileDatabase;
		profileDatabase.PromoteNewsFeedEnabledSetting = false;
		profileDatabase.Update();
	}

	private void EnableNewsFeed(bool skipDefaultPartition)
	{
		string text = "UPDATE dbo.Tenants SET NewsFeedEnabled = 1";
		if (skipDefaultPartition)
		{
			text = text + " WHERE PartitionID != '" + SPServiceApplicationUtilities.DefaultPartitionId.ToString() + "'";
		}
		using SqlCommand sqlCommand = new SqlCommand(text);
		sqlCommand.CommandType = CommandType.Text;
		SqlSession.ExecuteNonQuery(sqlCommand);
	}
}
