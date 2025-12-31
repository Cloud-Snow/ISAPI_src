using System;
using System.Globalization;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class CreateSSSApplicationStateInfo : GlobalAdminPageBase
{
	protected EncodedLiteral stateInfoLiteral;

	protected PageLevelError pageLevelError;

	protected EncodedLiteral pageTitle;

	protected EncodedLiteral pageTitleInTitleArea;

	public override string PageToRedirectOnCancel => "/Applications.aspx";

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Page.IsPostBack)
		{
			return;
		}
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (context != null)
		{
			stateInfoLiteral.Text = context.RetrieveDataFromSessionState("StateInfo") as string;
			AdminMode adminMode = (AdminMode)context.RetrieveDataFromSessionState("Mode");
			if (adminMode == AdminMode.Edit)
			{
				pageTitle.Text = Resources.ResourceManager.GetString("SSSAdmin_EditSSSvcAppPageTitle");
			}
		}
		else
		{
			SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		Page.Response.Clear();
		Page.Response.Write("<script type=\"text/javascript\">window.frameElement.commitPopup();</script>");
		Page.Response.End();
	}

	public CreateSSSApplicationStateInfo()
	{
	}
}
