namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityFeedApplications
{
	internal const int ActivityFeedApplications_Number = 3;

	internal const string ActivityFeed_UserProfileChange_Application = "UserProfileChange_Gatherer";

	internal const string ActivityFeed_SocialData_Application = "SocialData_Gatherer";

	internal const string ActivityFeed_ChangeMarker_Application = "ChangeMarker_Gatherer";

	internal const int ActivityFeed_UserProfileChange_Application_Index = 0;

	internal const int ActivityFeed_SocialData_Application_Index = 1;

	internal const int ActivityFeed_ChangeMarker_Application_Index = 2;

	internal static string[] ActivityFeed_ApplicationNames = new string[3] { "UserProfileChange_Gatherer", "SocialData_Gatherer", "ChangeMarker_Gatherer" };

	internal static int[][] ActivityApplicationTypeAssociations = new int[3][]
	{
		new int[12]
		{
			0, 1, 2, 3, 4, 5, 6, 7, 8, 9,
			13, 16
		},
		new int[4] { 10, 11, 12, 15 },
		new int[1] { 14 }
	};
}
