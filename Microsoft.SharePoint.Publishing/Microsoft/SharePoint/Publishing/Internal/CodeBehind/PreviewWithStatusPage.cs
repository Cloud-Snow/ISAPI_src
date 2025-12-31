using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Design;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class PreviewWithStatusPage : BasePublishingPage
{
	protected HtmlGenericControl messageBox;

	protected HtmlGenericControl previewFrame;

	protected EncodedLiteral pageTitleLiteral;

	protected HyperLink snippetGalleryLink;

	protected HyperLink fileLocationLink;

	private FileWithStatus fileWithStatus;

	private AssociatedFile associatedFile;

	private DesignFile designFile;

	private List<FileMessage> messages;

	private SPListItem editableItem;

	private string createNewPageQueryString;

	protected override SPBasePermissions RightsRequired => CommonUtilities.DesignerRequiredRightsMask;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		string text = base.Request.QueryString["Url"];
		if (text == null)
		{
			return;
		}
		SPWeb web = SPContext.Current.Web;
		editableItem = AssociatedFile.GetEditableListItem(web, CommonUtilities.ConcatUrls(web.ServerRelativeUrl, text));
		fileWithStatus = DesignUtilities.GetFileWithStatus(web, editableItem);
		associatedFile = fileWithStatus as AssociatedFile;
		if (associatedFile != null)
		{
			associatedFile.LoadConversionMessagesFromNonEditableListItem();
		}
		designFile = associatedFile as DesignFile;
		if (designFile != null)
		{
			snippetGalleryLink.NavigateUrl = designFile.GetGalleryPath(designFile.GetServerRelativeNonEditablePath());
		}
		else
		{
			snippetGalleryLink.Visible = false;
		}
		string keyOrValueToEncode = DesignUtilities.GetMasterPageGalleryRelativeUrl(associatedFile.GetEditablePath(editableItem.Url)).Replace("/", "\\");
		string text2 = "FileLocation.aspx?location=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode);
		fileLocationLink.NavigateUrl = text2;
		fileLocationLink.Attributes["onclick"] = "javascript:openDialog('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text2) + "', function(dialogResult, returnValue){});return false;";
		if (!Page.IsPostBack)
		{
			return;
		}
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		string text3 = base.Request.Form["changedUrl"];
		if (text3 != null && !string.IsNullOrEmpty(text3))
		{
			string text4 = TaxonomyNavigation.GetPageUrlForFriendlyUrl(base.Site, text3);
			if (string.IsNullOrEmpty(text4))
			{
				text4 = text3;
			}
			SPListItem listItem;
			using (SPWeb sPWeb = base.Site.OpenWeb(text4, requireExactUrl: false))
			{
				listItem = sPWeb.GetListItem(text4);
			}
			if (listItem != null)
			{
				Uri uri = new Uri(text3);
				string text5 = uri.AbsolutePath;
				string query = uri.Query;
				if (query.IndexOf("DisplayMode", StringComparison.OrdinalIgnoreCase) >= 0 && query.IndexOf("ControlMode", StringComparison.OrdinalIgnoreCase) >= 0)
				{
					createNewPageQueryString = query;
				}
				else
				{
					text5 += query;
				}
				associatedFile.SpecifiedPreviewUrl = text5;
			}
		}
		else if (text3 != null)
		{
			associatedFile.SpecifiedPreviewUrl = "";
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ComponentRibbonHelper.RegisterHtmlDesignerClientScript(Page);
		SetScriptOnChangePreviewMenuItem();
		string text = associatedFile.GetPreviewPath();
		if (!string.IsNullOrEmpty(createNewPageQueryString))
		{
			text = ((text.IndexOf("?", StringComparison.OrdinalIgnoreCase) < 0) ? (text + createNewPageQueryString) : (text + createNewPageQueryString.Replace("?", "&")));
		}
		string[] queryStringKeysToTransfer = new string[2]
		{
			"OverrideMasterPageUrl",
			Microsoft.SharePoint.Publishing.Mobile.Constants.QueryStringAndCookieKey
		};
		previewFrame.Attributes["src"] = TransferQueryStrings(text, queryStringKeysToTransfer);
		messages = fileWithStatus.Messages();
		foreach (FileMessage message in messages)
		{
			messageBox.Controls.Add(message.RenderingControl);
		}
		pageTitleLiteral.Text = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("HtmlDesignPreviewWithStatusPageTitle", editableItem.Name));
	}

	private void SetScriptOnChangePreviewMenuItem()
	{
		Control control = Page.FindControl("previewToolBarMenuControl");
		Control control2 = control.Controls[0].FindControl("chagePreviewMenuTemplate");
		StringBuilder stringBuilder = new StringBuilder(SiteAdminUrls.GetUrl(SiteAdminPages.CreatePageDialog));
		stringBuilder.Append("?shouldRedirectPage=0&fromPreview=1");
		if (designFile != null && designFile.DesignType == DesignFile.DesignFileType.PageLayout)
		{
			stringBuilder.Append("&PLUrl=");
			stringBuilder.Append(designFile.GetNonEditablePath());
		}
		MenuItemTemplate menuItemTemplate = control2.FindControl("createNewPageItem") as MenuItemTemplate;
		menuItemTemplate.ClientOnClickScript = "openDialog('" + SPHttpUtility.EcmaScriptStringLiteralEncode(stringBuilder.ToString()) + "', createNewPageCallback)";
		StringBuilder stringBuilder2 = new StringBuilder(SiteAdminUrls.GetLayoutsFileUrl("ChangePreview.aspx", localized: false, base.Web, makeAbsolute: false));
		string specifiedPreviewUrl = associatedFile.SpecifiedPreviewUrl;
		if (!string.IsNullOrEmpty(specifiedPreviewUrl))
		{
			stringBuilder2.Append("?previewUrl=");
			stringBuilder2.Append(specifiedPreviewUrl);
		}
		if (designFile == null)
		{
			if (!string.IsNullOrEmpty(specifiedPreviewUrl))
			{
				stringBuilder2.Append("&");
			}
			else
			{
				stringBuilder2.Append("?");
			}
			stringBuilder2.Append("displayTemplate=1");
		}
		else if (designFile.DesignType == DesignFile.DesignFileType.PageLayout)
		{
			if (!string.IsNullOrEmpty(specifiedPreviewUrl))
			{
				stringBuilder2.Append("&");
			}
			else
			{
				stringBuilder2.Append("?");
			}
			stringBuilder2.Append("layoutPath=");
			stringBuilder2.Append(designFile.GetEditablePath(designFile.GetNonEditablePath()));
		}
		MenuItemTemplate menuItemTemplate2 = control2.FindControl("changePreviewItem") as MenuItemTemplate;
		menuItemTemplate2.ClientOnClickScript = "openDialog('" + SPHttpUtility.EcmaScriptStringLiteralEncode(stringBuilder2.ToString()) + "', changePreviewPageCallback)";
	}

	public static string GetBlankPreviewSrc()
	{
		return SPUtility.GetWebLayoutsFolder(SPContext.Current.Web) + "blank.htm";
	}

	private string TransferQueryStrings(string previewFrameSrc, string[] queryStringKeysToTransfer)
	{
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = previewFrameSrc.IndexOf("?", StringComparison.OrdinalIgnoreCase) >= 0;
		stringBuilder.Append(previewFrameSrc);
		foreach (string text in queryStringKeysToTransfer)
		{
			string text2 = Page.Request.QueryString[text];
			if (!string.IsNullOrEmpty(text2))
			{
				stringBuilder.Append(flag ? "&" : "?");
				stringBuilder.Append(text);
				stringBuilder.Append("=");
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text2));
				flag = true;
			}
		}
		return stringBuilder.ToString();
	}
}
