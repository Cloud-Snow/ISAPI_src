using System;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ContentTypeConverterSettingsPage : BasePublishingPage
{
	private const string ControlCssClass = "class=\"ms-authoringcontrols\"";

	private const string DisabledLink = "disabledConfig";

	private const string EnabledLink = "enabledConfig";

	private const string ListOfEnabledConverters = "g_enabledConverters";

	private const char SeparatorCharacter = '|';

	private const string ConverterIDSuffix = "ConverterId";

	private const string NameMarkupField = "converterGuid";

	private const string OnClickMarkupField = "onClick";

	private const string CheckBoxOnClickFunctionName = "CheckBoxOnClick()";

	private const string OnOKOrApplyButtonClickFunctionName = "OnOKOrApplyButtonClick()";

	private SPContentType currentContentType;

	private string enabledConvertersList = string.Empty;

	protected HtmlGenericControl individualConverters;

	protected HtmlInputHidden enabledConverters;

	protected Button buttonOKSettings;

	protected Button buttonApplySettings;

	protected Button buttonCancel;

	protected PlaceHolder converterListPlaceholder;

	protected string contentTypeName;

	protected PageError pageErrorControl;

	public static readonly SPBasePermissions RequiredRightsMask;

	protected SPContentType CurrentContentType
	{
		get
		{
			if (currentContentType == null)
			{
				string text = SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString.Get("ctype"));
				if (text != null && text.Length != 0)
				{
					currentContentType = RcaUtilities.FindContentTypeFromWeb(SPContext.Current.Web, text);
				}
			}
			return currentContentType;
		}
	}

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	protected void ButtonOKSettingsClick(object sender, EventArgs e)
	{
		ApplyChanges();
		RedirectToManageContentTypePage();
	}

	protected void ButtonCancelClick(object sender, EventArgs e)
	{
		RedirectToManageContentTypePage();
	}

	protected void ButtonApplySettingsClick(object sender, EventArgs e)
	{
		ApplyChanges();
	}

	protected void ButtonBrowseLocationsClick(object sender, EventArgs e)
	{
	}

	protected override void OnLoad(EventArgs e)
	{
		base.Web.Site.RootWeb.CheckPermissions(SPBasePermissions.ManageLists | SPBasePermissions.AddAndCustomizePages);
		base.OnLoad(e);
		converterListPlaceholder.Controls.Clear();
		converterListPlaceholder.Controls.Add(new LiteralControl("<table id=\"availableConvertersTable\">"));
		SPWebApplication webApplication = SPContext.Current.Site.WebApplication;
		SPDocumentConverterCollection documentConverters = webApplication.DocumentConverters;
		foreach (SPDocumentConverter item in documentConverters)
		{
			AddConverterConfigRow(item);
		}
		contentTypeName = CurrentContentType.Name;
		converterListPlaceholder.Controls.Add(new LiteralControl("</table>"));
		if (!Page.IsPostBack)
		{
			LoadValues();
		}
		SPPageContentManager.RegisterHiddenField(this, "g_enabledConverters", enabledConvertersList);
		SPPageContentManager.RegisterClientScriptBlock(this, typeof(Page), "enabledConfig", "g_EnabledLink = 'enabledConfig';");
		SPPageContentManager.RegisterClientScriptBlock(this, typeof(Page), "disabledConfig", "g_DisabledLink = 'disabledConfig';");
		buttonOKSettings.OnClientClick = "OnOKOrApplyButtonClick()";
		buttonApplySettings.OnClientClick = "OnOKOrApplyButtonClick()";
		if (!webApplication.DocumentConversionsEnabled)
		{
			pageErrorControl.ErrorText = Resources.GetString("ContentTypeConvSettingsDocConversionDisabled");
			HidePageContents();
		}
		else if (CurrentContentType.Id.IsChildOf(SPBuiltInContentTypeId.Folder))
		{
			pageErrorControl.ErrorText = Resources.GetString("ContentTypeConvSettingsFolderContentType");
			HidePageContents();
		}
		else if (!CurrentContentType.Id.IsChildOf(SPBuiltInContentTypeId.Document))
		{
			pageErrorControl.ErrorText = Resources.GetString("ContentTypeConvSettingsNoDocumentContentType");
			HidePageContents();
		}
	}

	internal void LoadValues()
	{
		_ = CurrentContentType;
	}

	private void RedirectToManageContentTypePage()
	{
		string url = "ManageContentType.aspx?" + SPHttpUtility.UrlKeyValueEncode("ctype", CurrentContentType.Id.ToString());
		SPUtility.Redirect(url, SPRedirectFlags.RelativeToLayoutsPage, Context);
	}

	private void HidePageContents()
	{
		SPPageContentManager.RegisterStartupScript(this, typeof(Page), "ShowOnlyErrorPage", "var element = document.getElementById('HideOnErrorSpan'); element.style.display = 'none';");
	}

	private void ApplyChanges()
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		string[] enabledIds = SPHttpUtility.HtmlDecode(enabledConverters.Value).Split('|');
		SPDocumentConverterCollection documentConverters = SPContext.Current.Site.WebApplication.DocumentConverters;
		foreach (SPDocumentConverter item in documentConverters)
		{
			RcaContentTypeConvertersEnableState rcaContentTypeConvertersEnableState = new RcaContentTypeConvertersEnableState(CurrentContentType);
			if (IsEnabledId(item.Id.ToString(), enabledIds))
			{
				rcaContentTypeConvertersEnableState.EnableTransformer(item.ConverterId);
			}
			else
			{
				rcaContentTypeConvertersEnableState.DisableTransformer(item.ConverterId);
			}
			rcaContentTypeConvertersEnableState.Update();
		}
	}

	private static bool IsEnabledId(string id, string[] enabledIds)
	{
		foreach (string text in enabledIds)
		{
			if (text == id)
			{
				return true;
			}
		}
		return false;
	}

	private void AddConverterConfigRow(SPDocumentConverter transformer)
	{
		transformer.LanguageCulture = CultureInfo.CurrentUICulture;
		RcaContentTypeConvertersEnableState rcaContentTypeConvertersEnableState = new RcaContentTypeConvertersEnableState(CurrentContentType);
		string text = transformer.Id.ToString();
		string text2 = SPHttpUtility.NoEncode(transformer.ConverterSettingsForContentType) + "?";
		text2 += SPHttpUtility.UrlKeyValueEncode("ctype");
		text2 += "=";
		string text3 = SPHttpUtility.UrlKeyValueEncode(CurrentContentType.Id.ToString());
		text2 += text3;
		text2 += "&";
		text2 += SPHttpUtility.NoEncode("Converter");
		text2 += "=";
		text3 = SPHttpUtility.UrlKeyValueEncode(transformer.ConverterId.ToString());
		text2 += text3;
		text2 += "&";
		text2 += SPHttpUtility.NoEncode("OriginalSource");
		text2 += "=";
		text2 += SPHttpUtility.UrlKeyValueEncode(FinishUrl);
		CheckBox checkBox = new CheckBox();
		checkBox.Text = SPHttpUtility.HtmlEncode(transformer.DisplayName);
		checkBox.Checked = rcaContentTypeConvertersEnableState.IsTransformerEnabled(transformer.ConverterId);
		checkBox.ID = text + "ConverterId";
		checkBox.Attributes.Add("converterGuid", text);
		checkBox.Attributes.Add("onClick", "CheckBoxOnClick()");
		converterListPlaceholder.Controls.Add(new LiteralControl("<tr><td class=\"ms-authoringcontrols\" nowrap>"));
		converterListPlaceholder.Controls.Add(checkBox);
		converterListPlaceholder.Controls.Add(new LiteralControl("</td><td style=\"width:10px\"></td><td class=\"ms-authoringcontrols\" nowrap>"));
		if (transformer.ConverterSettingsForContentType != null && transformer.ConverterSettingsForContentType.Length != 0)
		{
			converterListPlaceholder.Controls.Add(new LiteralControl("<a id=\"" + checkBox.ClientID + "disabledConfig\" disabled=true >" + Resources.GetFormattedString("ConfigureDocumentTransformerLink") + "</a>"));
			converterListPlaceholder.Controls.Add(new LiteralControl("<a style=\"display:none\" id=\"" + checkBox.ClientID + "enabledConfig\" href=\"" + SPHttpUtility.HtmlUrlAttributeEncode(text2) + SPHttpUtility.UrlKeyValueEncode("Source", CommonUtilities.CurrentUri.PathAndQuery) + "\" title=\"" + Resources.GetFormattedString("ConfigureDocumentTransformerLinkTitle") + "\">" + Resources.GetFormattedString("ConfigureDocumentTransformerLink") + "</a>"));
		}
		converterListPlaceholder.Controls.Add(new LiteralControl("</td></tr>"));
	}
}
