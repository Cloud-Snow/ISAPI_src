using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Contains the GUID constants for a user profile privacy policy. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PrivacyPolicyIdConstants
{
	/// <summary>Returns a GUID that is used to represent the memberships from a distribution list. </summary>
	public static readonly Guid MembershipsFromDistributionLists = new Guid("A88B9DCB-5B82-41E4-8A19-17672F307B95");

	/// <summary>Returns a GUID that is used to represent the memberships from SharePoint sites.</summary>
	public static readonly Guid MembershipsFromSharePointSites = new Guid("8BB1220F-DE8B-4771-AC3A-0551242CF2BD");

	/// <summary>Returns a GUID that is used to represent the recommendations of a user's colleagues to the user.</summary>
	public static readonly Guid MyColleaguesRecommendations = new Guid("C954F763-BA52-47f0-AC9E-77638DDEA656");

	/// <summary>Returns a GUID that is used to represent a user's colleagues on a My Site.</summary>
	public static readonly Guid MyColleaguesOnMySite = new Guid("EE96E8D6-FBC6-4bc1-838F-25C8F0535E4C");

	/// <summary>Returns a GUID that is used to represent links on a My Site.</summary>
	public static readonly Guid MyLinksOnMySite = new Guid("861D8FB6-7012-4cd9-A7A0-A615AED038B3");

	/// <summary>Returns a GUID that is used to represent links to personalization sites on a My Site.</summary>
	public static readonly Guid MyPersonalizationLinksOnMySite = new Guid("E21FE63D-0BF6-42c0-85BC-AC8031552558");

	public static readonly Guid AutoPopulateColleaguesFromOrgs = new Guid("C2A76725-4C93-4809-9F96-6E5398CDEB56");

	public static readonly Guid FollowPersonOnMySite = new Guid("7CFE3D62-EEFE-46c6-AE85-989E2F559796");

	public static readonly Guid FollowContentOnMySite = new Guid("9698571C-D2BD-49c4-B543-1B58A3483391");

	public static readonly Guid FollowTagOnMySite = new Guid("59CA8150-B8AE-4b1d-9440-4198B7EB7D5F");

	public static readonly Guid TagItemOnMySite = new Guid("FC41ADCB-B1C1-4b3a-B14F-25AE476993DF");

	public static readonly Guid BirthdayCelebrationOnMySite = new Guid("0A194917-801F-4247-82CF-B82B3051BBD4");

	public static readonly Guid JobTitleChangeOnMySite = new Guid("7934FB47-6EDD-4edb-946F-B21704584011");

	public static readonly Guid WorkplaceAnniversaryOnMySite = new Guid("1005011E-6A1F-471c-B7CB-2E0C6B4330A5");

	public static readonly Guid AskMeAboutUpdateOnMySite = new Guid("689B4A9B-6713-4f32-A213-4650934359B2");

	public static readonly Guid NoteBoardPostOnMySite = new Guid("6B538843-F958-4aa8-B393-AB3CE0F94C47");

	public static readonly Guid RatingItemOnMySite = new Guid("2E4CCFB6-06A3-49fb-84C8-6410DF47732B");

	public static readonly Guid BlogPostNotification = new Guid("7A486DB5-4363-4cd6-94A9-B7E680323A17");

	public static readonly Guid DiscussionPostNotification = new Guid("77B048CB-95DC-47ff-812C-966C8127226C");

	/// <summary>Do not use the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyIdConstants" /> constructor.</summary>
	public PrivacyPolicyIdConstants()
	{
	}
}
