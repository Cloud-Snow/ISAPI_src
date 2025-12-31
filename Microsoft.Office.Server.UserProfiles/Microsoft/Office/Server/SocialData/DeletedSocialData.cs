using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Abstract base class representing a piece of social data whose information has been deleted from the database.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class DeletedSocialData
{
	private UserProfile m_Owner;

	private Uri m_Url;

	private DateTime m_DeletedTime;

	public UserProfile Owner => m_Owner;

	public Uri Url => m_Url;

	public DateTime DeletedTime => m_DeletedTime;

	internal DeletedSocialData(UserProfile owner, Uri url, DateTime deletedTime)
	{
		m_Owner = owner;
		m_Url = url;
		m_DeletedTime = deletedTime;
	}
}
