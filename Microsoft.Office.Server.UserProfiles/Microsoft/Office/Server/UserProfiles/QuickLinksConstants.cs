using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.UserProfiles;

internal class QuickLinksConstants
{
	internal const int Ordinal_Id = 0;

	internal const int Ordinal_ItemSecurity = 1;

	internal const int Ordinal_GroupType = 2;

	internal const int Ordinal_GroupTitle = 3;

	internal const int Ordinal_PolicyId = 4;

	internal const int Ordinal_Links_Title = 5;

	internal const int Ordinal_Links_Url = 6;

	internal const int Ordinal_Links_ContentClass = 7;

	internal const int Ordinal_Colleagues_IsWorkgroup = 4;

	public const string Fields_User = "UserID";

	public const string Fields_PreferredName = "PreferredName";

	public const string Fields_Title = "Title";

	public const string Fields_PersonTitle = "PersonTitle";

	public const string Fields_URL = "PageURL";

	public const string Fields_LinkID = "LinkID";

	public const string Fields_Group = "Group";

	public const string Fields_GroupType = "GroupType";

	public const string Fields_PolicyId = "PolicyId";

	public const string Fields_ItemSecurity = "ItemSecurity";

	public const string Fields_ContentClass = "ContentClass";

	public const string Fields_LinkedUser = "LinkUserID";

	public const string Fields_LinkedUserIsWorkgroup = "LinkUserIdIsWorkgroup";

	public const string Fields_LinkedMembership = "LinkMemberGroupId";

	public const string Fields_Email = "Email";

	public const string Fields_SipAddress = "SipAddress";

	public const string Fields_AccountName = "NTName";

	public const string Fields_Weight = "Weight";

	public const string Fields_AboutMe = "AboutMe";

	public const string Fields_Department = "Department";

	public const string Fields_PictureURL = "PictureURL";

	public const string Fields_IsAboutMeVisible = "IsAboutMeVisible";

	public const string Fields_IsPictureURLVisible = "IsPictureURLVisible";

	public const string Fields_RecordId = "RecordId";

	public const string Fields_ColleagueRecordId = "ColleagueRecordId";

	public const string Fields_MemberCount = "MemberCount";

	public const string Fields_OrganizationID = "OrganizationID";

	public const string Fields_OrganizationGuid = "OrganizationGuid";

	public const string Fields_OrganizationDisplayName = "OrganizationDisplayName";

	public const string Fields_ParentType = "ParentType";

	public const string Fields_ParentRecordId = "ParentRecordID";

	public const string Fields_ChildrenCount = "ChildrenCount";

	public const string Fields_ProfileSubtypeId = "ProfileSubtypeID";

	public const string Fields_OrganizationProfileSubtypeId = "OrganizationProfileSubtypeID";

	public const string Fields_ProfileSubtypeName = "ProfileSubtypeName";

	public const string Fields_StatusNotes = "StatusNotes";

	public const string LinkType_GenericDocument = "Document";

	public const string UI_Fields_Type = "Type";

	public const string UI_Fields_PublicString = "Privacy";

	public const string UI_Page_AdminRecycleBin = "AdminRecycleBin.aspx";

	public const string UI_Page_Edit = "QuickLinks.aspx";

	public const string UI_Page_EditDialog = "QuickLinksDialog.aspx";

	public const string UI_Page_EditDialogForm = "QuickLinksDialogForm.aspx";

	public const string UI_Page_LinksMacroView = "MyQuickLinks.aspx";

	public const string UI_Page_MembershipsMacroView = "MyMemberships.aspx";

	public const string UI_Page_MyBraryFirstRun = "MyBraryFirstRun.aspx";

	public const string UI_Page_ContactsMacroView = "MyContactLinks.aspx";

	public const string UI_Page_MySite = "MySite.aspx";

	public const string UI_Page_PeopleView = "MyPeople.aspx";

	public const string UI_Page_Profile = "Person.aspx";

	public const string UI_Page_ProfileImmersive = "PersonImmersive.aspx";

	public const string UI_Page_WhatsNew = "Default.aspx";

	public const string UI_Page_Tasks_Active = "RecentlyAssigned.aspx";

	public const string UI_Page_Tasks_AllTasks = "AllTasks.aspx";

	public const string UI_Page_Tasks_CompletedTasks = "CompletedTasks.aspx";

	public const string UI_Page_Tasks_Highlights = "Highlights.aspx";

	public const string UI_Page_Tasks_QuickLaunchNavKey = "MyTasksDashboardQuickLaunch";

	public const string UI_Page_OrganizationView = "OrganizationView.aspx";

	public const string UI_Page_SearchResults = "OSSSearchResults.aspx";

	public const string UI_Page_RecentDocuments = "RecentDocuments.aspx";

	public const string UI_Page_Redirect_AdminRecycleBin = "AdminRecycleBin";

	public const string UI_Page_Redirect_DocumentsAll = "AllDocuments";

	public const string UI_Page_Redirect_DocumentsLocal = "LocalDocuments";

	public const string UI_Page_Redirect_DocumentsFollowed = "FollowedDocuments";

	public const string UI_Page_Redirect_DocumentsShared = "SharedDocuments";

	public const string UI_Page_Redirect_GroupDocuments = "GroupDocuments";

	public const string UI_Page_Redirect_RecentDocuments = "RecentDocuments";

	public const string UI_Page_Redirect_TasksAll = "AllTasks";

	public const string UI_Page_Redirect_SitesAll = "AllSites";

	public const string UI_Page_Redirect_SitesLocal = "LocalSites";

	public const string UI_Page_Redirect_SiteFolders = "SiteFolders";

	public const string UI_Page_Redirect_FollowedAll = "FollowedContent";

	public const string UI_Page_Source_OnPrem = "SP";

	public const string UI_Page_Source_OnPrem2010 = "SP2010";

	public const string UI_Page_Source_OnPrem2016 = "SP2016";

	internal const int MAX_TITLE_CHARS = 500;

	internal const int MAX_GROUP_CHARS = 50;

	internal const int MAX_CONTENTCLASS_CHARS = 200;

	internal const int MAX_URL_CHARS = 2048;

	public const string HiddenField_Title = "QuickLinksTitle";

	public const string HiddenField_GUID = "QuickLinksGUID";

	public const string HiddenField_URL = "QuickLinksUrl";

	public const string HiddenField_Type = "QuickLinksType";

	public const string HiddenField_STSListType = "QuickLinksListType";

	public const string HiddenField_Return = "QuickLinksReturnUrl";

	public const string HiddenField_AddColleaguesAccountName = "AddColleaguesId";

	public static string LocString_DefaultGroup => StringResourceManager.GetString("QuickLinks_DefaultGroup_Text");

	public static string LocString_BestBetGroup => StringResourceManager.GetString("QueryBase_GroupByRankBestBetsTitle_Label");

	public static string LocString_DocLibsGroup => StringResourceManager.GetString("QueryBase_GroupByRankDocLibsTitle_Label");

	public static string LocString_AssetLibsGroup => StringResourceManager.GetString("QueryBase_GroupByRankAssetLibsTitle_Label");

	public static string LocString_ProcRepsGroup => StringResourceManager.GetString("QueryBase_GroupByRankProcRepsTitle_Label");

	public static string LocString_OrganizationGroup => StringResourceManager.GetString("MyPage_PrivacyLevel_Org_Text");

	public static string LocString_PeersGroup => StringResourceManager.GetString("UserProfileViewer_ManagesWebPart_Peers_Text");

	public static string LocString_ManagerGroup => StringResourceManager.GetString("UserProfileViewer_ManagesWebPart_Manager_Text");

	public static string LocString_DirectReportsGroup => StringResourceManager.GetString("UserProfileViewer_ManagesWebPart_DirectReports_Text");

	public static string LocString_DistributionListsGroup => StringResourceManager.GetString("ProfileStore_Memberships_DistributionLists");

	public static string LocString_TeamSitesGroup => StringResourceManager.GetString("ProfileStore_Memberships_SharePointSites");
}
