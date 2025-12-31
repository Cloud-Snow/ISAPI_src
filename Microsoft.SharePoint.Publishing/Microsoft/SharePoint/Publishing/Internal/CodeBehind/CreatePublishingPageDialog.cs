using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CreatePublishingPageDialog : BasePublishingPage
{
	private string folderUrl;

	private string pageTitle;

	protected Label targetLibraryLabel;

	protected Label nameLabel;

	protected TextBox nameInput;

	protected Label nameAdjustmentLabel;

	protected DocumentLibraryFileExistValidator fileExistValidator;

	protected Button createButton;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		fileExistValidator.DocumentLibrary = (SPDocumentLibrary)base.CurrentPublishingWeb.PagesList;
		string text = base.Request.QueryString.Get("Name");
		folderUrl = base.Request.QueryString.Get("RootFolder");
		if (!Page.IsPostBack)
		{
			if (!string.IsNullOrEmpty(text))
			{
				nameInput.Text = text;
				nameInput.Visible = false;
				nameAdjustmentLabel.Visible = false;
				nameLabel.Text = SPHttpUtility.HtmlEncode(SPResource.GetString("CreateWebPageWithName", text));
				createButton.Focus();
			}
			else
			{
				if (base.CurrentPublishingWeb.GetBooleanProperty("__AllowSpacesInNewPageName", defaultValue: false))
				{
					nameAdjustmentLabel.Visible = false;
				}
				nameLabel.Text = SPHttpUtility.HtmlEncode(SPResource.GetString("CreateWebPageNewPageName"));
				nameInput.Focus();
			}
			nameInput.MaxLength = 123;
			SPList pagesList = base.CurrentPublishingWeb.PagesList;
			targetLibraryLabel.Text = SPHttpUtility.HtmlEncode(SPResource.GetString("CreateWebPageTargetLibrary", pagesList.Title));
		}
		else if (!base.CurrentPublishingWeb.GetBooleanProperty("__AllowSpacesInNewPageName", defaultValue: false))
		{
			pageTitle = nameInput.Text;
			if (pageTitle.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
			{
				pageTitle = pageTitle.Remove(checked(pageTitle.Length - ".aspx".Length));
			}
			if (nameInput.Visible)
			{
				nameInput.Text = nameInput.Text.Replace(' ', '-');
			}
		}
	}

	protected void CreateButton_Click(object sender, EventArgs e)
	{
		string requestedName = nameInput.Text;
		if (!Page.IsValid)
		{
			return;
		}
		SPLongOperation.Begin(delegate(SPLongOperation longOperation)
		{
			PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
			PublishingPage publishingPage = null;
			if (!requestedName.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
			{
				requestedName += ".aspx";
			}
			if (string.IsNullOrEmpty(folderUrl))
			{
				publishingPage = currentPublishingWeb.AddPublishingPage(requestedName, currentPublishingWeb.DefaultPageLayout);
			}
			else
			{
				SPFolder sPFolder = null;
				string url = CommonUtilities.ConcatUrls(folderUrl, requestedName);
				SPUtility.CreateParentFoldersForFile(currentPublishingWeb.PagesList, url, createAsListItem: false);
				sPFolder = currentPublishingWeb.Web.GetFolder(folderUrl);
				publishingPage = currentPublishingWeb.AddPublishingPage(requestedName, currentPublishingWeb.DefaultPageLayout, sPFolder);
			}
			if (publishingPage != null && pageTitle != null)
			{
				publishingPage.Title = pageTitle;
				publishingPage.Update();
			}
			FinishUrl = ConsoleUtilities.DesignModeUrl(publishingPage.ListItem.File.ServerRelativeUrl);
			if (!string.IsNullOrEmpty(base.Request.QueryString.Get("IsDlg")))
			{
				longOperation.EndScript("window.frameElement.navigateParent('" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.UrlPathEncode(FinishUrl, allowHashParameter: false)) + "');");
			}
			else
			{
				longOperation.End(FinishUrl);
			}
		});
	}
}
