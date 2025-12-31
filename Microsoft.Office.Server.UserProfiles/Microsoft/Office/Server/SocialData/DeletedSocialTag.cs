using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents a social tag whose information has been deleted from the database.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DeletedSocialTag : DeletedSocialData
{
	private Guid m_TermID;

	public Guid TermID => m_TermID;

	internal DeletedSocialTag(UserProfile owner, Uri url, DateTime deletedTime, Guid termID)
		: base(owner, url, deletedTime)
	{
		m_TermID = termID;
	}
}
