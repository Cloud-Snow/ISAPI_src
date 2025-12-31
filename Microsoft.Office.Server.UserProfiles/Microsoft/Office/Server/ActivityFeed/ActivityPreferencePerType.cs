using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Contains an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object and a Boolean value indicating whether a preference for this type has been set.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityPreferencePerType
{
	private ActivityType m_ActivityType;

	private bool m_IsSet;

	/// <summary>Gets or sets an ActivityType object for which a preference can be stored.</summary>
	public ActivityType ActivityType
	{
		get
		{
			return m_ActivityType;
		}
		set
		{
			m_ActivityType = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether a user wants to see the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object stored in this ActivityPreferencePerType in a feed.</summary>
	public bool IsSet
	{
		get
		{
			return m_IsSet;
		}
		set
		{
			m_IsSet = value;
		}
	}

	/// <summary>Creates an instance of an ActivityPreferencePerType object.</summary>
	public ActivityPreferencePerType()
	{
	}
}
