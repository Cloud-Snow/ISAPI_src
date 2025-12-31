using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents a social comment whose information has been deleted from the database.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DeletedSocialComment : DeletedSocialData
{
	private DateTime m_LastModifiedTime;

	public DateTime LastModifiedTime => m_LastModifiedTime;

	internal DeletedSocialComment(UserProfile owner, Uri url, DateTime deletedTime, DateTime lastModifiedTime)
		: base(owner, url, deletedTime)
	{
		m_LastModifiedTime = lastModifiedTime;
	}
}
