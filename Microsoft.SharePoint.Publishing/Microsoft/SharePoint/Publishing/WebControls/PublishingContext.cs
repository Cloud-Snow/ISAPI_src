using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Adding this control to a Publishing page creates input fields on the page that are important for authoring-related operations.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingContext : WebControl
{
	/// <param name="e"></param>
	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	protected override void OnLoad(EventArgs e)
	{
		string text = string.Empty;
		string text2 = string.Empty;
		if (Page.IsPostBack)
		{
			text = HttpContext.Current.Request.Form.Get("MSOAuthoringConsole_FormContext");
			text2 = HttpContext.Current.Request.Form.Get("MSOAC_EditDuringWorkflow");
		}
		if (text == null)
		{
			text = string.Empty;
		}
		if (text2 == null)
		{
			text2 = string.Empty;
		}
		SPPageContentManager.RegisterHiddenField(Page, "MSOAuthoringConsole_FormContext", text);
		SPPageContentManager.RegisterHiddenField(Page, "MSOAC_EditDuringWorkflow", text2);
		base.OnLoad(e);
	}

	/// <summary>Initializes a new instance of the PublishingContext object.</summary>
	public PublishingContext()
	{
	}
}
