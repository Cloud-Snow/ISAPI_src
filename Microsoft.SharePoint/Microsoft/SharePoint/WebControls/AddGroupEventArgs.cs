using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents information by processes that consume AddGroup events.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AddGroupEventArgs : EventArgs
{
	private LinkSection m_linkSection;

	private SPCustomActionGroupElement m_element;

	/// <summary>Gets the Microsoft.SharePoint.WebControls.LinkSection object associated with the AddGroup event.</summary>
	public LinkSection LinkSection => m_linkSection;

	internal SPCustomActionGroupElement CustomActionGroupElement => m_element;

	/// <summary>Instantiates an AddGroupEventArgs object.</summary>
	/// <param name="linkSection">A Microsoft.SharePoint.WebControls.LinkSection object representing the event information.</param>
	public AddGroupEventArgs(LinkSection linkSection)
	{
		m_linkSection = linkSection;
	}

	internal AddGroupEventArgs(LinkSection linkSection, SPCustomActionGroupElement element)
	{
		m_linkSection = linkSection;
		m_element = element;
	}
}
