using System.Globalization;

namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityFeedTypes
{
	internal const int ActivityFeedTypes_Number = 17;

	internal const string ActivityFeed_ProfilePropertyChange_Type = "ProfilePropertyChange";

	internal const string ActivityFeed_Birthday_Reminder_Type = "Birthday_Reminder";

	internal const string ActivityFeed_Birthday_Today_Type = "Birthday_Today";

	internal const string ActivityFeed_WorkplaceAnniversary_Reminder_Type = "WorkplaceAnniversary_Reminder";

	internal const string ActivityFeed_WorkplaceAnniversary_Today_Type = "WorkplaceAnniversary_Today";

	internal const string ActivityFeed_ColleagueAddition_Type = "ColleagueAddition";

	internal const string ActivityFeed_TitleChange_Type = "TitleChange";

	internal const string ActivityFeed_ManagerChange_Type = "ManagerChange";

	internal const string ActivityFeed_BlogUpdate_Type = "BlogUpdate";

	internal const string ActivityFeed_DLMembershipChange_Type = "DLMembershipChange";

	internal const string ActivityFeed_SocialTaggingByColleague_Type = "SocialTaggingByColleague";

	internal const string ActivityFeed_NoteboardPosts_Type = "NoteboardPosts";

	internal const string ActivityFeed_SocialTaggingByAnyone_Type = "SocialTaggingByAnyone";

	internal const string ActivityFeed_SharingInterest_Type = "SharingInterest";

	internal const string ActivityFeed_ChangeMarker_Type = "INTERNAL_ChangeMarker";

	internal const string ActivityFeed_SocialRatings_Type = "SocialRatings";

	internal const string ActivityFeed_Status_Message_Type = "StatusMessage";

	internal const int ActivityFeed_ProfilePropertyChange_Type_Index = 0;

	internal const int ActivityFeed_Birthday_Reminder_Type_Index = 1;

	internal const int ActivityFeed_Birthday_Today_Type_Index = 2;

	internal const int ActivityFeed_WorkplaceAnniversary_Reminder_Type_Index = 3;

	internal const int ActivityFeed_WorkplaceAnniversary_Today_Type_Index = 4;

	internal const int ActivityFeed_ColleagueAddition_Type_Index = 5;

	internal const int ActivityFeed_TitleChange_Type_Index = 6;

	internal const int ActivityFeed_ManagerChange_Type_Index = 7;

	internal const int ActivityFeed_BlogUpdate_Type_Index = 8;

	internal const int ActivityFeed_DLMembershipChange_Type_Index = 9;

	internal const int ActivityFeed_SocialTaggingByColleague_Type_Index = 10;

	internal const int ActivityFeed_NoteboardPosts_Type_Index = 11;

	internal const int ActivityFeed_SocialTaggingByAnyone_Type_Index = 12;

	internal const int ActivityFeed_SharingInterest_Type_Index = 13;

	internal const int ActivityFeed_ChangeMarker_Type_Index = 14;

	internal const int ActivityFeed_SocialRatings_Type_Index = 15;

	internal const int ActivityFeed_Status_Message_Type_Index = 16;

	internal static string[] ActivityFeedTypeResourceName = new string[17]
	{
		"ActivityFeed_ProfilePropertyChange_Type_Display", "ActivityFeed_Birthday_Reminder_Type_Display", "ActivityFeed_Birthday_Today_Type_Display", "ActivityFeed_WorkplaceAnniversary_Reminder_Type_Display", "ActivityFeed_WorkplaceAnniversary_Today_Type_Display", "ActivityFeed_ColleagueAddition_Type_Display", "ActivityFeed_TitleChange_Type_Display", "ActivityFeed_ManagerChange_Type_Display", "ActivityFeed_BlogUpdate_Type_Display", "ActivityFeed_DLMembershipChange_Type_Display",
		"ActivityFeed_SocialTaggingByColleague_Type_Display", "ActivityFeed_NoteboardPosts_Type_Display", "ActivityFeed_SocialTaggingByAnyone_Type_Display", "ActivityFeed_SharingInterest_Type_Display", "ActivityFeed_ChangeMarker_Type_Display", "ActivityFeed_SocialRatings_Type_Display", "ActivityFeed_Status_Message_Type_Display"
	};

	internal static string[] ActivityFeedTypeNames = new string[17]
	{
		"ProfilePropertyChange", "Birthday_Reminder", "Birthday_Today", "WorkplaceAnniversary_Reminder", "WorkplaceAnniversary_Today", "ColleagueAddition", "TitleChange", "ManagerChange", "BlogUpdate", "DLMembershipChange",
		"SocialTaggingByColleague", "NoteboardPosts", "SocialTaggingByAnyone", "SharingInterest", "INTERNAL_ChangeMarker", "SocialRatings", "StatusMessage"
	};

	internal string[] ActivityFeedTypeDisplayNames = new string[17]
	{
		"ProfilePropertyChange", "Birthday_Reminder", "Birthday_Today", "WorkplaceAnniversary_Reminder", "WorkplaceAnniversary_Today", "ColleagueAddition", "TitleChange", "ManagerChange", "BlogUpdate", "DLMembershipChange",
		"SocialTaggingByColleague", "NoteboardPosts", "SocialTaggingByAnyone", "SharingInterest", "INTERNAL_ChangeMarker", "SocialRatings", "StatusMessage"
	};

	internal static int[][] ActivityTypeTemplateAssociations = new int[17][]
	{
		new int[2] { 0, 1 },
		new int[1] { 2 },
		new int[1] { 3 },
		new int[1] { 4 },
		new int[1] { 5 },
		new int[2] { 6, 7 },
		new int[1] { 8 },
		new int[1] { 9 },
		new int[1] { 10 },
		new int[2] { 11, 12 },
		new int[2] { 13, 14 },
		new int[1] { 15 },
		new int[1] { 16 },
		new int[2] { 17, 18 },
		new int[1] { 19 },
		new int[1] { 20 },
		new int[1] { 21 }
	};

	internal static int[][] TypeDuplicatesToRemove = new int[17][]
	{
		null,
		null,
		new int[1] { 1 },
		null,
		new int[1] { 4 },
		null,
		null,
		null,
		null,
		null,
		null,
		null,
		null,
		null,
		null,
		null,
		null
	};

	internal static int[] TypeIndexesToSecurityTrim = new int[5] { 8, 10, 11, 12, 15 };

	internal ActivityFeedTypes()
	{
		checked
		{
			for (int i = 0; i < 17; i++)
			{
				string resourceString = Microsoft.Office.Server.ActivityFeed.Utilities.GetResourceString("OsrvCore", ActivityFeedTypeResourceName[i], (uint)CultureInfo.CurrentCulture.LCID);
				if (!string.IsNullOrEmpty(resourceString))
				{
					ActivityFeedTypeDisplayNames[i] = resourceString;
				}
			}
		}
	}
}
