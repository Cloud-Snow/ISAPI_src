using System;
using System.Globalization;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class ManageTargetApplicationStateInfo : GlobalAdminPageBase
{
	protected EncodedLiteral TargetAppPageTitle;

	protected EncodedLiteral TargetAppPageTitleInTitleArea;

	protected EncodedLiteral StateInfoLiteral;

	protected PageLevelError pageLevelError;

	protected Button BtnOK;

	protected ButtonSection BtnSectionBottom;

	private string pageToRedirectOnOK;

	protected override bool AccessibleByDelegatedAdminGroup => true;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (!Page.IsPostBack)
		{
			if (context != null)
			{
				AdminMode adminMode = (AdminMode)context.RetrieveDataFromSessionState("Mode");
				if (adminMode == AdminMode.Edit)
				{
					TargetAppPageTitle.Text = Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture);
					TargetAppPageTitleInTitleArea.Text = Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture);
				}
				StateInfoLiteral.Text = context.RetrieveDataFromSessionState("StateInfo") as string;
				BtnSectionBottom.ShowStandardCancelButton = false;
			}
			else
			{
				SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
			}
		}
		pageToRedirectOnOK = "ManageSSSvcApplication.aspx?AppId=" + context.RetrieveDataFromSessionState("AppId");
	}

	protected void BtnOK_Click(object sender, EventArgs e)
	{
		SPUtility.Redirect(pageToRedirectOnOK, SPRedirectFlags.Static, HttpContext.Current);
	}

	public ManageTargetApplicationStateInfo()
	{
	}
}
