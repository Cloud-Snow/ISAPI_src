using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the PagingButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PagingButton : TemplateBasedControl
{
	/// <summary>Gets the name of the default template for the PagingButton component.</summary>
	/// <returns>A string that contains the name of the default template.</returns>
	protected override string DefaultTemplateName => "PagingButton";

	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			try
			{
				SPList parentList = base.RenderContext.ViewContext.View.ParentList;
				if (parentList != null && !parentList.DoesUserHavePermissionsForUI(SPBasePermissions.ViewFormPages, checkFolder: true))
				{
					return false;
				}
				return base.Visible;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6625088u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "Failed to Check Visible property for PagingButton. Exception: {1}", ex);
			}
			return false;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Handles the pre-render event of an PagingButton object.</summary>
	/// <param name="e">An EventArgs object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		Literal literal = (Literal)TemplateContainer.FindControl("WebPartQualifier");
		if (literal != null)
		{
			literal.Text = base.RenderContext.ViewContext.Qualifier;
		}
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			ScriptLink.RegisterOnDemand(Page, "offline.js", localizable: false);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.PagingButton" /> class.</summary>
	public PagingButton()
	{
	}
}
