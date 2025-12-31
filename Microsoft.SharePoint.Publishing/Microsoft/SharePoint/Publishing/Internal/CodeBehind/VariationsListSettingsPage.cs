using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class VariationsListSettingsPage : BasePublishingPage
{
	private const string ListQueryStringParamName = "List";

	protected PageError pageErrorControl;

	protected InputFormSection listSyncStateSection;

	protected RadioButton enableVariationsUpdatesTrue;

	protected RadioButton enableVariationsUpdatesFalse;

	protected ButtonSection okCancelButtonSection;

	protected Button buttonOkUpdatePage;

	protected Button buttonCancel;

	protected DelegateControl listTranslatableColumnsDelegate;

	private MultiLingualResourceList multiLangList;

	private SPList currentList;

	protected SPList CurrentList
	{
		get
		{
			if (currentList == null)
			{
				string text = SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString["List"]);
				if (!string.IsNullOrEmpty(text))
				{
					Guid uniqueID = new Guid(text);
					currentList = base.Web.Lists[uniqueID];
				}
			}
			return currentList;
		}
	}

	private bool IsVariationsInErrorMode => !string.IsNullOrWhiteSpace(pageErrorControl.ErrorText);

	private void SetPageErrorString(string errorMessage)
	{
		pageErrorControl.ErrorText = errorMessage;
		pageErrorControl.Visible = true;
		listSyncStateSection.Visible = false;
		if (SPUtility.ContextCompatibilityLevel < 15)
		{
			okCancelButtonSection.Visible = false;
			return;
		}
		buttonOkUpdatePage.Visible = false;
		buttonCancel.Text = SPResource.GetString(CultureInfo.CurrentCulture, "PageStateOkButton");
	}

	protected override void OnLoad(EventArgs e)
	{
		base.Web.CheckPermissions(SPBasePermissions.ManageLists | SPBasePermissions.AddAndCustomizePages);
		base.OnLoad(e);
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(base.Web);
		CancelUrl = base.Request.QueryString["Source"];
		if (!publishingWeb.IsInVariationHierarchy)
		{
			SetPageErrorString(Resources.GetString("VariationsErrorListNotInVariationsHierarchy"));
			return;
		}
		if (publishingWeb.IsInVariationSourceHierarchy)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(SiteAdminUrls.GetUrl(SiteAdminPages.CreateVariation));
			stringBuilder.Append("?mode=list&");
			stringBuilder.Append("VariationsPageBase");
			stringBuilder.Append("=");
			ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(CurrentList);
			stringBuilder.Append(objectSerializer.Id);
			stringBuilder.Append("&Source=");
			stringBuilder.Append(base.Request.QueryString["Source"]);
			SPUtility.Redirect(stringBuilder.ToString(), SPRedirectFlags.Default, HttpContext.Current);
			return;
		}
		multiLangList = new MultiLingualResourceList(CurrentList);
		if (!multiLangList.MultiLingualResource)
		{
			SetPageErrorString(Resources.GetString("VariationsErrorListNotNominated"));
			return;
		}
		FinishUrl = multiLangList.RootFolderUrl;
		listSyncStateSection.Visible = true;
		if (!base.IsPostBack)
		{
			enableVariationsUpdatesTrue.Checked = multiLangList.IsReceivingUpdates;
			enableVariationsUpdatesFalse.Checked = !enableVariationsUpdatesTrue.Checked;
		}
	}

	protected void ButtonOkUpdatePageClick(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "PageSecurityValidationFailed"));
		}
		if (!IsVariationsInErrorMode)
		{
			multiLangList.IsReceivingUpdates = enableVariationsUpdatesTrue.Checked;
			multiLangList.Update();
		}
		if (listTranslatableColumnsDelegate != null && listTranslatableColumnsDelegate.Controls.Count == 1 && listTranslatableColumnsDelegate.Controls[0] is IFormDelegateControlSource formDelegateControlSource)
		{
			try
			{
				formDelegateControlSource.OnFormSave(null);
			}
			catch (InvalidOperationException)
			{
				return;
			}
		}
		RedirectToFinishUrl();
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (!IsVariationsInErrorMode && listTranslatableColumnsDelegate != null && listTranslatableColumnsDelegate.Controls.Count == 1 && listTranslatableColumnsDelegate.Controls[0].Visible)
		{
			okCancelButtonSection.Visible = true;
		}
	}
}
