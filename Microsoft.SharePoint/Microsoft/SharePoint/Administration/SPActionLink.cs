using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an action that is displayed for a service on the Services on Server page in the SharePoint Central Administration Web site.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPActionLink
{
	private SPActionLinkType m_linkType;

	private string m_url;

	private string m_promptMessage;

	/// <summary>Gets the type of action for the link.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPActionLinkType" /> value that indicates the type of action.</returns>
	public SPActionLinkType LinkType => m_linkType;

	/// <summary>Gets the URL for the link.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string Url => m_url;

	/// <summary>Gets the prompt message that is displayed before taking the action.</summary>
	/// <returns>A string that contains the message that is displayed.</returns>
	public string PromptMessage => m_promptMessage;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPActionLink" /> class based on the specified link type, URL, and prompt message.</summary>
	/// <param name="linkType">An <see cref="T:Microsoft.SharePoint.Administration.SPActionLinkType" /> value that specifies the link type.</param>
	/// <param name="url">A string that contains the URL.</param>
	/// <param name="promptMessage">A string that contains the message to display in a dialog box before the action occurs.</param>
	public SPActionLink(SPActionLinkType linkType, string url, string promptMessage)
	{
		m_linkType = linkType;
		m_url = url;
		m_promptMessage = promptMessage;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPActionLink" /> class based on the specified URL.</summary>
	/// <param name="url">A string that contains the URL.</param>
	public SPActionLink(string url)
	{
		m_linkType = SPActionLinkType.UserInterface;
		m_url = url;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPActionLink" /> class based on the specified link type.</summary>
	/// <param name="linkType">An <see cref="T:Microsoft.SharePoint.Administration.SPActionLinkType" /> value that specifies the link type.</param>
	public SPActionLink(SPActionLinkType linkType)
	{
		m_linkType = linkType;
	}
}
