using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Contains the property constants to be passed into the indexer of the <see cref="F:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PropertyConstants
{
	/// <summary>Specifies the name of the property that contains user profile information about the user associated with a specified user profile.</summary>
	public const string AboutMe = "AboutMe";

	/// <summary>Specifies the name of the property that contains the user name for a user associated with a specified user profile.</summary>
	public const string AccountName = "AccountName";

	/// <summary>Specifies the name of the property that contains the security identifier () for a user associated with a specified user profile.</summary>
	public const string SID = "SID";

	/// <summary>Specifies the name of the property that contains the user name for a user associated with a specified user profile.</summary>
	public const string UserName = "UserName";

	/// <summary>Specifies the name of the property that contains the names of direct reports for a user associated with a specified user profile.</summary>
	public const string DirectReports = "DirectReports";

	/// <summary>Specifies the name of the property that contains the list of links that are displayed in the My Links portion of a specified user profile.</summary>
	public const string QuickLinks = "QuickLinks";

	/// <summary>Specifies the name of the property that contains the GUID for a user associated with a specified user profile.</summary>
	public const string UserGuid = "UserProfile_GUID";

	/// <summary>Specifies the name of the property that contains the first name for a user associated with a specified user profile.</summary>
	public const string FirstName = "FirstName";

	/// <summary>Specifies the name of the property that contains the last name for a user associated with a specified user profile.</summary>
	public const string LastName = "LastName";

	/// <summary>Specifies the name of the property that contains the manager name for a user associated with a specified user profile.</summary>
	public const string Manager = "Manager";

	public const string DCId = "DCId";

	public const string FilterOutUserCreation = "FilterOutUserCreation";

	public const string IsUnifiedGroup = "IsUnifiedGroup";

	/// <summary>Specifies the name of the property that contains the preferred name for a user associated with a specified user profile.</summary>
	public const string PreferredName = "PreferredName";

	/// <summary>Specifies the name of the property that contains the personal space information for a user associated with a specified user profile.</summary>
	public const string PersonalSpace = "PersonalSpace";

	/// <summary>Specifies the name of the property that contains the URL of a picture associated with a specified user profile.</summary>
	public const string PictureUrl = "PictureURL";

	/// <summary>Specifies the name of the property that contains a Web site URL identified by the user associated with a specified user profile.</summary>
	public const string WebSite = "WebSite";

	/// <summary>Specifies the name of the property that contains the work phone number for a user associated with a specified user profile.</summary>
	public const string WorkPhone = "WorkPhone";

	/// <summary>Specifies the name of the property that contains the work e-mail address for a user associated with a specified user profile.</summary>
	public const string WorkEmail = "WorkEmail";

	/// <summary>Specifies the name of the property that contains the office location for a user associated with a specified user profile.</summary>
	public const string Office = "Office";

	/// <summary>Specifies the name of the property that contains the job title for a user associated with a specified user profile.</summary>
	public const string Title = "Title";

	/// <summary>Specifies the name of the property that contains the department name for a user associated with a specified user profile.</summary>
	public const string Department = "Department";

	/// <summary>Specifies the name of the property that contains the GUID of an instance of the Active Directory directory service associated with a specified user profile.</summary>
	public const string ADGuid = "ADGuid";

	/// <summary>Specifies the name of the property that contains the URL to use to redirect to the public view of a specified user profile.</summary>
	public const string PublicSiteRedirect = "PublicSiteRedirect";

	/// <summary>Specifies the name of the property that contains the assistant information for a user associated with a specified user profile.</summary>
	public const string Assistant = "Assistant";

	/// <summary>Specifies the name of the property that contains the home phone number for a user associated with a specified user profile.</summary>
	public const string HomePhone = "HomePhone";

	/// <summary>Specifies the name of the property that contains the cell phone number for a user associated with a specified user profile.</summary>
	public const string CellPhone = "CellPhone";

	/// <summary>Specifies the name of the property that contains the fax number for a user associated with a specified user profile</summary>
	public const string Fax = "Fax";

	/// <summary>Specifies the name of the property that contains the dotted line display for a user associated with a specified user profile.</summary>
	public const string Dottedline = "SPS-Dotted-line";

	/// <summary>Specifies the name of the property that contains the peers information for a user associated with a specified user profile.</summary>
	public const string Peers = "SPS-Peers";

	/// <summary>Specifies the name of the property that contains the responsibility information for a user associated with a specified user profile.</summary>
	public const string Responsibility = "SPS-Responsibility";

	/// <summary>Specifies the name of the property that contains the skills information for a user associated with a specified user profile.</summary>
	public const string Skills = "SPS-Skills";

	/// <summary>Specifies the name of the property that contains the interests information for a user associated with a specified user profile.</summary>
	public const string Interests = "SPS-Interests";

	public const string HashTags = "SPS-HashTags";

	/// <summary>Specifies the name of the property that contains the Session Initiation Protocol (SIP) address for a user associated with a specified user profile.</summary>
	public const string SipAddress = "SPS-SipAddress";

	public const string SIPPrefix = "sip:";

	public const int SIPPrefixLength = 4;

	public const string CAPSSMTPPrefix = "SMTP:";

	public const string SMTPPrefix = "smtp:";

	public const int SMTPPrefixLength = 5;

	/// <summary>Specifies the name of the property that contains the birthday date for a user associated with a specified user profile.</summary>
	public const string Birthday = "SPS-Birthday";

	/// <summary>Specifies the name of the property that contains the hire date for a user associated with a specified user profile.</summary>
	public const string HireDate = "SPS-HireDate";

	/// <summary>Specifies the name of the property that contains the past projects information for a user associated with a specified user profile.</summary>
	public const string PastProjects = "SPS-PastProjects";

	/// <summary>Specifies the name of the property that contains the school information for a user associated with a specified user profile.</summary>
	public const string School = "SPS-School";

	/// <summary>Specifies the name of the property that contains the My Site upgrade information for a user associated with a specified user profile.</summary>
	public const string MySiteUpgrade = "SPS-MySiteUpgrade";

	/// <summary>Specifies the name of the property that contains the do not suggest list for a user associated with a specified user profile.</summary>
	public const string DontSuggestList = "SPS-DontSuggestList";

	/// <summary>Specifies the name of the property that contains the colleague name that was added most recently for a user associated with a specified user profile.</summary>
	public const string LastColleagueAdded = "SPS-LastColleagueAdded";

	/// <summary>Specifies the name of the property that contains the Microsoft Office Outlook Web Access URL for a user associated with a specified user profile.</summary>
	public const string OutlookWebAccessUrl = "SPS-OWAUrl";

	public const string ResourceSID = "SPS-ResourceSID";

	public const string ResourceAccountName = "SPS-ResourceAccountName";

	public const string MasterAccountName = "SPS-MasterAccountName";

	public const string Location = "SPS-Location";

	public const string TimeZone = "SPS-TimeZone";

	public const string DistinguishedName = "SPS-DistinguishedName";

	public const string SourceObjectDN = "SPS-SourceObjectDN";

	public const string EmailOptin = "SPS-EmailOptin";

	public const string LastKeywordAdded = "SPS-LastKeywordAdded";

	public const string StatusNotes = "SPS-StatusNotes";

	public const string PhoneticDisplayName = "SPS-PhoneticDisplayName";

	public const string PhoneticFirstName = "SPS-PhoneticFirstName";

	public const string PhoneticLastName = "SPS-PhoneticLastName";

	public const string DisplayOrder = "SPS-DisplayOrder";

	public const string SPSClaimProviderID = "SPS-ClaimProviderID";

	public const string SPSClaimProviderType = "SPS-ClaimProviderType";

	public const string JobTitle = "SPS-JobTitle";

	public const string UserPrincipalName = "SPS-UserPrincipalName";

	public const string SPSDepartment = "SPS-Department";

	public const string Preferences = "SPS-Section-Preferences";

	public const string PictureTimestamp = "SPS-PictureTimestamp";

	public const string PicturePlaceholderState = "SPS-PicturePlaceholderState";

	public const string PictureExchangeSyncState = "SPS-PictureExchangeSyncState";

	public const string MSOnlineObjectId = "msOnline-ObjectId";

	public const string PointPublishingPersonalSiteUrl = "SPS-PointPublishingUrl";

	public const string TenantInstanceId = "SPS-TenantInstanceId";

	public const string MUILanguages = "SPS-MUILanguages";

	public const string ContentLanguages = "SPS-ContentLanguages";

	public const string Locale = "SPS-Locale";

	public const string AdjustHijriDays = "SPS-AdjustHijriDays";

	public const string CalendarType = "SPS-CalendarType";

	public const string AltCalendarType = "SPS-AltCalendarType";

	public const string ShowWeeks = "SPS-ShowWeeks";

	public const string WorkDays = "SPS-WorkDays";

	public const string WorkDayStartHour = "SPS-WorkDayStartHour";

	public const string WorkDayEndHour = "SPS-WorkDayEndHour";

	public const string TimeFormat = "SPS-TimeFormat";

	public const string FirstDayOfWeek = "SPS-FirstDayOfWeek";

	public const string FirstWeekOfYear = "SPS-FirstWeekOfYear";

	public const string Time24 = "SPS-Time24";

	public const string RegionalSettingsFollowWeb = "SPS-RegionalSettings-FollowWeb";

	public const string RegionalSettingsInitialized = "SPS-RegionalSettings-Initialized";

	public const string Parent = "SPS-Parent";

	public const string ParentType = "SPS-ParentType";

	public const string AboutUs = "SPS-AboutUs";

	public const string LogoUrl = "SPS-LogoURL";

	public const string MailNickName = "MailNickName";

	public const string Description = "Description";

	public const string Url = "Url";

	public const string Member = "Member";

	public const string SourceReference = "SourceReference";

	public const string GroupType = "GroupType";

	public const string DataSource = "domain";

	public const string PrivacyActivity = "SPS-PrivacyActivity";

	public const string PrivacyPeople = "SPS-PrivacyPeople";

	public const string PersonalSiteCapabilities = "SPS-PersonalSiteCapabilities";

	public const string PersonalSiteInstantiationState = "SPS-PersonalSiteInstantiationState";

	public const string PersonalSiteFirstCreationTime = "SPS-PersonalSiteFirstCreationTime";

	public const string PersonalSiteLastCreationTime = "SPS-PersonalSiteLastCreationTime";

	public const string PersonalSiteNumberOfRetries = "SPS-PersonalSiteNumberOfRetries";

	public const string PersonalSiteFirstCreationError = "SPS-PersonalSiteFirstCreationError";

	public const string FeedIdentifier = "SPS-FeedIdentifier";

	public const string O15FirstRunExperience = "SPS-O15FirstRunExperience";

	public const string ClaimID = "SPS-ClaimID";

	public const string ClaimProviderID = "SPS-ClaimProviderID";

	public const string ClaimProviderType = "SPS-ClaimProviderType";

	public const string SavedUserName = "SPS-SavedAccountName";

	public const string SavedSID = "SPS-SavedSID";

	public const string Domain = "domain";

	public const string IsSharePointOnlineObject = "SPO-IsSPO";

	public const string IsPlaceholderObject = "SPO-IsPlaceholder";

	public const string TenantDN = "TenantDN";

	public const string ObjectExistsAttribute = "SPS-ObjectExists";

	public const string ObjectGuidAttribute = "SPS-ObjectGuid";

	public const string OfficeGraphEnabled = "OfficeGraphEnabled";

	public const string UserType = "SPS-UserType";

	public const string HideFromAddressLists = "SPS-HideFromAddressLists";

	public const string RecipientTypeDetails = "SPS-RecipientTypeDetails";

	public const string DelveFlags = "DelveFlags";

	public const string PulseMRUPeople = "PulseMRUPeople";

	internal PropertyConstants()
	{
	}

	internal static bool IsOOBPhone(ProfileSubtypeProperty prop)
	{
		if (!prop.Name.Equals("WorkPhone", StringComparison.OrdinalIgnoreCase) && !prop.Name.Equals("CellPhone", StringComparison.OrdinalIgnoreCase) && !prop.Name.Equals("HomePhone", StringComparison.OrdinalIgnoreCase))
		{
			return prop.Name.Equals("Fax", StringComparison.OrdinalIgnoreCase);
		}
		return true;
	}
}
