using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Event argument to allow consumers of FeatureLinkSections and FeatureLinks to listen as links are added and make any desired modifications.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AddLinkEventArgs : EventArgs
{
	private HyperLink link;

	private SPCustomActionElement element;

	public HyperLink Link => link;

	internal SPCustomActionElement CustomActionElement => element;

	/// <param name="link"></param>
	public AddLinkEventArgs(HyperLink link)
	{
		this.link = link;
	}

	internal AddLinkEventArgs(HyperLink link, SPCustomActionElement element)
	{
		this.link = link;
		this.element = element;
	}
}
