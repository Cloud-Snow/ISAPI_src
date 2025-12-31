using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChange" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileChangeCollection : List<ProfileBaseChange>
{
	internal UserProfileChangeToken m_originalQueryToken;

	private bool m_bIsCountLimited;

	private int maxNumberOfChangesReturned = 1000;

	internal int ActualNumberOfChangesReturned;

	public UserProfileChangeToken ChangeToken => new UserProfileChangeToken(this, m_originalQueryToken);

	/// <summary>Indicates whether the changes that can be represented in a collection have exceeded the maximum number.</summary>
	/// <returns>If the changes have exceeded the maximum number, the value is true; otherwise false.</returns>
	public bool HasExceededCountLimit
	{
		get
		{
			if (!m_bIsCountLimited)
			{
				return ActualNumberOfChangesReturned >= maxNumberOfChangesReturned;
			}
			return false;
		}
	}

	internal UserProfileChangeCollection(UserProfileChangeToken originalQueryToken, bool isCountLimited)
	{
		m_originalQueryToken = originalQueryToken;
		m_bIsCountLimited = isCountLimited;
	}
}
