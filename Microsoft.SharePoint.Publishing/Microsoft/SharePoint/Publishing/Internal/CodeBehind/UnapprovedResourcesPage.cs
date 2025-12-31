using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class UnapprovedResourcesPage : UnsecuredLayoutsPageBase
{
	private string pageTitle;

	protected HtmlTableCell bodyText;

	protected Label fileTitle;

	public string PageTitle => pageTitle;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		pageTitle = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PageDetails"));
		if (Page.Master is DialogMaster dialogMaster)
		{
			dialogMaster.OkButton.OnClientClick = "doCancel()";
			dialogMaster.OkButton.Focus();
		}
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "ClientCancelButtonSuppressor", "document.getElementById('CancelButton').style.display = 'none';var cancelButton = document.getElementById('CancelButton');var cancelButtonTd = cancelButton.parentElement;cancelButtonTd.style.display = 'none';");
	}
}
