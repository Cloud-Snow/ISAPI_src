using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the personalization link manager.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PersonalizationLinkManager : PrivacyItemManagerBase<PersonalizationLink>
{
	/// <summary>Gets the default policy. </summary>
	/// <returns>The default policy.</returns>
	public override PrivacyPolicyItem DefaultPolicy => (PrivacyPolicyItem)PrivacyPolicyManager.GetInstance(m_objOwnerProfile.ProfileManager)[PrivacyPolicyIdConstants.MyPersonalizationLinksOnMySite];

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalizationLinkManager" /> class.</summary>
	/// <param name="userProfile">The <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object of the personalization link manager.</param>
	public PersonalizationLinkManager(UserProfile userProfile)
		: base(userProfile, Microsoft.Office.Server.UserProfiles.InternalQueryType.PersonalizationLinks)
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
	}

	internal override PersonalizationLink[] GetItemsFromPrivacyItemLoader(Microsoft.Office.Server.UserProfiles.PrivacyItemLoader privacyItemLoader, Privacy privacyLevel)
	{
		return privacyItemLoader.GetPersonalizationLinks(privacyLevel).ToArray();
	}

	/// <summary>Creates a personalization link.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalizationLink" /> object.</returns>
	/// <param name="strTitle">The title for the personalization link.</param>
	/// <param name="uri">The Uniform Resource Identifier (URI) for the personalization link.</param>
	public PersonalizationLink Create(string strTitle, Uri uri)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		PersonalizationLink[] items = GetItems();
		PersonalizationLink personalizationLink = null;
		PersonalizationLink[] array = items;
		foreach (PersonalizationLink personalizationLink2 in array)
		{
			if (personalizationLink2.Url != null && UrlUtility.EquivalentUris(uri, new Uri(personalizationLink2.Url)))
			{
				personalizationLink = personalizationLink2;
				break;
			}
		}
		if (personalizationLink == null)
		{
			return new PersonalizationLink(m_objOwnerProfile, strTitle, uri);
		}
		if (personalizationLink.Title == null || !personalizationLink.Title.Equals(strTitle, StringComparison.OrdinalIgnoreCase))
		{
			personalizationLink.Title = strTitle;
			personalizationLink.Commit();
		}
		return personalizationLink;
	}
}
