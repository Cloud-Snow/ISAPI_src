using System;
using System.Security.Permissions;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class DesignMapDrive : DesignPage
{
	protected EncodedLiteral mapDriveDescription;

	protected HtmlGenericControl requiredCheckOutOnDiv;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		base.SubTitle = Resources.GetString("HtmlDesignManagerMapDrive");
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = CreateNetworkDriveLink("/_catalogs/masterpage/");
		mapDriveDescription.Text = Resources.GetFormattedString("HtmlDesignPageMapDriveDescription", text);
		listGallery = SPContext.Current.Site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog);
		if (listGallery.ForceCheckout)
		{
			requiredCheckOutOnDiv.Visible = true;
		}
		else
		{
			requiredCheckOutOnDiv.Visible = false;
		}
	}
}
