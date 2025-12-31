namespace Microsoft.Office.Server.UserProfiles;

internal class ColleagueData
{
	internal long RecordID { get; set; }

	internal long LinkID { get; set; }

	internal ColleagueGroupType GroupType { get; set; }

	internal string GroupTitle { get; set; }

	internal Privacy ColleaguePrivacyLevel { get; set; }

	internal bool IsInWorkgroup { get; set; }
}
