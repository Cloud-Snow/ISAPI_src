using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a published link to a Windows SharePoint Services 3.0 site that is targeted to the current user. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ServerLink
{
	private string m_Title;

	private string m_Url;

	private long m_LinkType;

	private bool m_IsMember;

	private bool m_IsPublished;

	internal string m_TargetTo;

	internal string TargetTo
	{
		get
		{
			return m_TargetTo;
		}
		set
		{
			m_TargetTo = value;
		}
	}

	/// <summary>Gets or sets the title of the published link.</summary>
	/// <returns>The title of the published link.</returns>
	public string Title
	{
		get
		{
			return m_Title;
		}
		set
		{
			m_Title = value;
		}
	}

	/// <summary>Gets or sets the URL to the published link.</summary>
	/// <returns>A string representing the site URL.</returns>
	public string Url
	{
		get
		{
			return SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(m_Url, ServerApplication.CurrentUrlZone);
		}
		set
		{
			m_Url = value;
		}
	}

	/// <summary>Gets or sets the link type.</summary>
	/// <returns>One of the <see cref="T:Microsoft.Office.Server.UserProfiles.ServerLinkTypes" /> enumeration values.</returns>
	public long LinkType
	{
		get
		{
			return m_LinkType;
		}
		set
		{
			m_LinkType = value;
		}
	}

	/// <summary>Returns a Boolean value that specifies whether the current user has membership to the server link.</summary>
	/// <returns>If the current user has a membership to the server link, true; otherwise, false.</returns>
	public bool IsMember
	{
		get
		{
			return m_IsMember;
		}
		set
		{
			m_IsMember = value;
		}
	}

	/// <summary>Returns a Boolean value that specifies whether the link represented by the server link is published.</summary>
	/// <returns>If the link is published, true; otherwise, false.</returns>
	public bool IsPublished
	{
		get
		{
			return m_IsPublished;
		}
		set
		{
			m_IsPublished = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.ServerLink" /> class.</summary>
	public ServerLink()
	{
	}
}
