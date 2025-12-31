using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[Obsolete("This class is obsolete.")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class BusinessDataSynchronizerPage : SiteAdminPage
{
	private const string NoItemsKey = "NoItems";

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected Label ConfirmationText;

	protected Label ErrorText;

	protected Button BtnSave;

	private Guid listId;

	private Guid webId;

	private string columnName;

	private string columnTitle;

	private LobSystemInstance sysinst;

	public BusinessDataSynchronizerPage()
	{
		base.Load += Page_Load;
	}

	private void Page_Load(object sender, EventArgs args)
	{
		try
		{
			listId = SPRequestParameterUtility.GetValue<Guid?>(Page.Request, "ListId").Value;
			SPWeb web = SPContext.Current.Web;
			webId = web.ID;
			SPList list = web.Lists.GetList(listId, fetchMetadata: true);
			int num = checked(list.ItemCount - list.Folders.Count);
			if (num == 0)
			{
				ConfirmationText.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(StringResourceManager.GetString(LocStringId.BusinessDataSync_NoItems_Text));
				ViewState["NoItems"] = true;
				return;
			}
			columnName = SPRequestParameterUtility.GetValue<string>(Page.Request, "ColumnName");
			SPField fieldByInternalName = list.Fields.GetFieldByInternalName(columnName);
			if (!(fieldByInternalName is BusinessDataField))
			{
				throw new BusinessDataListConfigurationException("The field " + columnName + " is not a business data field");
			}
			columnTitle = fieldByInternalName.Title;
			pageTitle.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.BusinessDataSync_Title), new object[1] { columnTitle }));
			pageHeader.Text = SPHttpUtility.NoEncode(pageTitle.Text);
			BusinessDataField businessDataField = (BusinessDataField)fieldByInternalName;
			sysinst = ApplicationRegistry.GetLobSystemInstanceByName(businessDataField.SystemInstanceName);
			ConfirmationText.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.BusinessDataSync_Confirmation_Text), new object[2] { num, sysinst.Name }));
		}
		catch (Exception ex)
		{
			ErrorText.Text = SPHttpUtility.NoEncode(BdcClientUtil.ConstructErrorMessage(ex, sysinst, null, execution: false));
			BtnSave.Enabled = false;
			ULS.SendTraceTag(925989225u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception thrown while loading BusinessDataSynchronizer page " + ex.ToString());
		}
	}

	protected void BtnSave_Click(object sender, EventArgs e)
	{
		bool flag = false;
		try
		{
			flag = SPUtility.ValidateFormDigest();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929593709u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in  BtnSave_Click method of BusinessDataSynchronizer page " + ex.ToString());
		}
		if (flag)
		{
			if (ViewState["NoItems"] != null)
			{
				ReturnToList();
			}
			BusinessDataSynchronizerJob businessDataSynchronizerJob = new BusinessDataSynchronizerJob();
			sysinst.GetProperties();
			businessDataSynchronizerJob.WebId = webId;
			businessDataSynchronizerJob.ListId = listId;
			businessDataSynchronizerJob.ColumnName = columnName;
			businessDataSynchronizerJob.ColumnTitle = columnTitle;
			businessDataSynchronizerJob.SrpName = "Not Valid: See O14:292971";
			businessDataSynchronizerJob.NavigateWhenDoneUrl = SPRequestParameterUtility.GetValue<string>(Page.Request, "Source");
			businessDataSynchronizerJob.Start(SPContext.Current.Site);
			SPUtility.Redirect(businessDataSynchronizerJob.StatusPageUrl, SPRedirectFlags.Default, Context);
			return;
		}
		throw new SPException(StringResourceManager.GetString(LocStringId.BDC_PageDigestInvalid));
	}

	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		ReturnToList();
	}

	private void ReturnToList()
	{
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "Source");
		if (!string.IsNullOrEmpty(value))
		{
			SPUtility.Redirect(value, SPRedirectFlags.DoNotEncodeUrl, Context);
		}
		if (ViewState["Referrer"] != null)
		{
			SPUtility.Redirect(ViewState["Referrer"].ToString(), SPRedirectFlags.DoNotEncodeUrl, Context);
		}
	}
}
