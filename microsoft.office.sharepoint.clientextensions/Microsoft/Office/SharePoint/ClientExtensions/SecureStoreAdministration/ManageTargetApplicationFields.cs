using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.SharePoint.ClientExtensions.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class ManageTargetApplicationFields : GlobalAdminPageBase, IPostBackEventHandler
{
	protected EncodedLiteral TargetAppPageTitle;

	protected EncodedLiteral TargetAppPageTitleInTitleArea;

	protected EncodedLiteral TargetAppPageTopLegend;

	protected EncodedLiteral TargetAppPageTopLegendForEdit;

	protected EncodedLiteral TargetAppFieldNote;

	protected PageLevelError pageLevelError;

	protected Button BtnOK;

	protected CredentialFieldSettingsSection CredentialFieldSettingsSection;

	private string pageToRedirectOnCancel;

	public override string PageToRedirectOnCancel => pageToRedirectOnCancel;

	protected override bool AccessibleByDelegatedAdminGroup => true;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (context == null)
		{
			SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
		}
		if (!Page.IsPostBack)
		{
			AdminMode adminMode = (AdminMode)context.RetrieveDataFromSessionState("Mode");
			CredentialFieldSettingsSection.ControlMode = adminMode;
			if (adminMode == AdminMode.Create)
			{
				TargetAppPageTopLegendForEdit.Visible = false;
			}
			else
			{
				TargetAppPageTopLegend.Visible = false;
				TargetAppFieldNote.Visible = false;
				CredentialFieldSettingsSection.TargetApplicationFields = context.RetrieveDataFromSessionState("TargetApplicationFields") as IList<TargetApplicationField>;
				TargetAppPageTitle.Text = Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle");
				TargetAppPageTitleInTitleArea.Text = Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle");
			}
			BtnOK.Text = Resources.ResourceManager.GetString("SSSAdmin_WizardPage_NextButtonNext_Text");
		}
		pageToRedirectOnCancel = "ManageSSSvcApplication.aspx?AppId=" + context.RetrieveDataFromSessionState("AppId");
	}

	protected void BtnOK_Click(object sender, EventArgs e)
	{
		if (Page.IsValid)
		{
			SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
			if (context == null)
			{
				SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
			}
			string errorMessage;
			DataTable fieldsInDataTable = CredentialFieldSettingsSection.GetFieldsInDataTable(out errorMessage);
			if (fieldsInDataTable == null)
			{
				pageLevelError.ErrorText = errorMessage;
				return;
			}
			context.PersistDataToSessionState("FieldDataTable", fieldsInDataTable);
			string value = context.TransitionToNextPage(redirect: false);
			StringBuilder stringBuilder = new StringBuilder(200);
			stringBuilder.Append(value);
			stringBuilder.Append("&appid=");
			stringBuilder.Append(context.RetrieveDataFromSessionState("AppId") as string);
			SPUtility.Redirect(stringBuilder.ToString(), SPRedirectFlags.Static, HttpContext.Current);
		}
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (string.IsNullOrEmpty(eventArgument))
		{
			throw new ArgumentNullException("eventArgument");
		}
		CredentialFieldSettingsSection.RaisePostBackEvent(eventArgument);
	}

	public ManageTargetApplicationFields()
	{
	}
}
