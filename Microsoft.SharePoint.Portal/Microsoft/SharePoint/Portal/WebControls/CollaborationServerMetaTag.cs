using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CollaborationServerMetaTag : Control
{
	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		output.Write("<meta");
		HttpEncodingUtility.HtmlAttributeEncode("name", "CollaborationServer", output);
		HttpEncodingUtility.HtmlAttributeEncode("Content", StringResourceManager.GetString(LocStringId.CollaborationServer_Content_Text), output);
		output.Write(">");
		base.Render(output);
	}

	public CollaborationServerMetaTag()
	{
	}
}
