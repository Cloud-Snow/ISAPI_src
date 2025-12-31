using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CmsSlwpAddEditLink : UnsecuredLayoutsPageBase, ICallbackEventHandler
{
	private enum Mode
	{
		Add,
		Edit
	}

	protected TextBox titleTextBox;

	protected TextBox descriptionTextBox;

	protected TextBox linkUrlPickerUrl;

	private TextBox linkUrlPickerUrl14;

	private bool isLinkUrlPickerUrl14Initialized;

	protected CheckBox openInNewWindowCheckBox;

	protected TextBox toolTipTextBox;

	protected TextBox imageUrlPickerUrl;

	private TextBox imageUrlPickerUrl14;

	private bool isImageUrlPickerUrl14Initialized;

	protected TextBox imageAltTextTextBox;

	protected CustomValidator descriptionCustomValidator;

	protected CustomValidator linkUrlCustomValidator;

	protected CustomValidator imageUrlCustomValidator;

	protected RadioButton itemLinkRadio;

	protected RadioButton personLinkRadio;

	protected PeopleEditor userPicker;

	protected HiddenField sipAddressHiddenField;

	protected PlaceHolder peopleControlsPlaceholder;

	protected Button checkSpellingButton;

	private string linkId;

	private Mode mode;

	private string loginName;

	protected PlaceHolder placeHolderHeaderPageTitle;

	private bool isReturningValue;

	protected TextBox LinkUrlPickerTextbox
	{
		get
		{
			if (SPUtility.ContextCompatibilityLevel >= 15)
			{
				return linkUrlPickerUrl;
			}
			if (!isLinkUrlPickerUrl14Initialized)
			{
				Control control = CommonUtilities.FindControlByWalking(titleTextBox, "linkUrlPicker_url");
				if (control != null)
				{
					linkUrlPickerUrl14 = control as TextBox;
				}
				isLinkUrlPickerUrl14Initialized = true;
			}
			return linkUrlPickerUrl14;
		}
	}

	protected TextBox ImageUrlPickerTextBox
	{
		get
		{
			if (SPUtility.ContextCompatibilityLevel >= 15)
			{
				return imageUrlPickerUrl;
			}
			if (!isImageUrlPickerUrl14Initialized)
			{
				Control control = CommonUtilities.FindControlByWalking(titleTextBox, "imageUrlPicker_url");
				if (control != null)
				{
					imageUrlPickerUrl14 = control as TextBox;
				}
				isImageUrlPickerUrl14Initialized = true;
			}
			return imageUrlPickerUrl14;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		ULS.Initialize();
		ULS.SendTraceTag(913273716u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditLink.OnInit");
		if (!CommonUtilities.IsSspAvailable())
		{
			peopleControlsPlaceholder.Controls.Clear();
			removePeoplePickerValidator();
		}
		base.OnInit(e);
		registerForEvents();
	}

	private void removePeoplePickerValidator()
	{
		if (Page.Validators.Contains(userPicker))
		{
			Page.Validators.Remove(userPicker);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		ULS.SendTraceTag(913273717u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditLink.OnLoad");
		string strA = Page.Request.QueryString["Mode"];
		if (string.Compare(strA, "Edit", StringComparison.OrdinalIgnoreCase) == 0)
		{
			mode = Mode.Edit;
			string text = Page.Request.QueryString["LinkId"];
			linkId = text;
		}
		if (mode == Mode.Add)
		{
			placeHolderHeaderPageTitle.Controls.Add(new LiteralControl(Resources.GetString("SlwpNewLinkText")));
		}
		else
		{
			placeHolderHeaderPageTitle.Controls.Add(new LiteralControl(Resources.GetString("SlwpEditLinkText")));
		}
		personLinkRadio.Attributes.Add("onclick", "setExpandPeoplePanel();");
		itemLinkRadio.Attributes.Add("onclick", "setExpandPeoplePanel();");
		if (Page.IsPostBack)
		{
			if (!personLinkRadio.Checked)
			{
				removePeoplePickerValidator();
			}
		}
		else
		{
			if (mode == Mode.Add)
			{
				itemLinkRadio.Checked = true;
				openInNewWindowCheckBox.Checked = false;
			}
			else
			{
				string text2 = Page.Request.QueryString["LoginName"];
				if (!string.IsNullOrEmpty(text2))
				{
					personLinkRadio.Checked = true;
					userPicker.CommaSeparatedAccounts = text2;
				}
			}
			titleTextBox.Focus();
		}
		string callbackEventReference = Page.ClientScript.GetCallbackEventReference(this, "arg", "populatePeopleFieldsCallback", "", useAsync: true);
		string script = "function populatePeopleFields(arg){" + callbackEventReference + ";}";
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "populatePeopleFields", script);
		SPWeb contextualWeb = ConsoleUtilities.ContextualWeb;
		string url = contextualWeb.Url;
		string text3 = SPHttpUtility.EcmaScriptStringLiteralEncode(CommonUtilities.ConcatUrls(url, "/_vti_bin/SpellCheck.asmx"));
		string text4 = SPHttpUtility.EcmaScriptStringLiteralEncode(SPUtility.GetWebLayoutsFolder(contextualWeb) + "SpellChecker.aspx");
		checkSpellingButton.OnClientClick = "onClickCheckSpellingWithExplicitLanguage('" + text3 + "', '" + text4 + "', false, " + SpellerLanguages.Default + ");return;";
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (!isReturningValue)
		{
			registerScriptVariables();
			SPPageContentManager.RegisterStartupScript(Page, typeof(CmsSlwpAddEditLink), "setExpandPeoplePanelOnLoad", "setExpandPeoplePanel();");
		}
		base.OnPreRender(e);
	}

	private void registerScriptVariables()
	{
		StringBuilder stringBuilder = new StringBuilder();
		string serverRelativeWebUrl = SiteAdminUrls.GetServerRelativeWebUrl(encodeUrlPath: true);
		stringBuilder.Append("var g_currentBaseWebUrl = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(serverRelativeWebUrl));
		stringBuilder.Append("';");
		if (Page.IsPostBack)
		{
			stringBuilder.Append("var g_isPostback = true;");
		}
		else
		{
			stringBuilder.Append("var g_isPostback = false;");
		}
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(CmsSlwpAddEditLink), "variablesScript", stringBuilder.ToString());
	}

	public void RaiseCallbackEvent(string eventArgument)
	{
		loginName = eventArgument;
	}

	public string GetCallbackResult()
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(loginName))
		{
			UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader().GetUserProfileManager();
			if (userProfileManager.UserExists(loginName))
			{
				UserProfile userProfile = userProfileManager.GetUserProfile(loginName);
				if (userProfile != null)
				{
					stringBuilder.Append(makeEncodedCallbackField("sipAddress", getUserProfilePropertyValue(userProfile, "SPS-SipAddress")));
					stringBuilder.Append("&");
					stringBuilder.Append(makeEncodedCallbackField("title", getUserProfilePropertyValue(userProfile, "PreferredName")));
					stringBuilder.Append("&");
					stringBuilder.Append(makeEncodedCallbackField("linkUrl", userProfile.PublicUrl.ToString()));
					stringBuilder.Append("&");
					stringBuilder.Append(makeEncodedCallbackField("imageUrl", GetUserImageUrl(userProfile)));
				}
			}
		}
		return stringBuilder.ToString();
	}

	private static string makeEncodedCallbackField(string fieldName, string fieldValue)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(fieldName);
		stringBuilder.Append("=");
		stringBuilder.Append(fieldValue);
		return SPHttpUtility.UrlKeyValueEncode(stringBuilder.ToString());
	}

	private static string getUserProfilePropertyValue(UserProfile profile, string property)
	{
		string text = (string)profile[property].Value;
		if (text == null)
		{
			text = string.Empty;
		}
		return text;
	}

	private static string GetUserImageUrl(UserProfile profile)
	{
		string text = getUserProfilePropertyValue(profile, "PictureURL");
		SPContext current = SPContext.Current;
		if (!string.IsNullOrEmpty(text) && SPUtility.IsCompatibilityLevel15Up && current != null && current.Site != null && current.Site.WebApplication != null && current.Site.WebApplication.CrossDomainPhotosEnabled && !UserProfileGlobal.IsUrlOnSameHostAndPort(text))
		{
			text = UserProfileGlobal.GetCrossDomainUserPhotoUrl(null, UserPhotoSize.Medium, text);
		}
		return text;
	}

	private string getLoginName()
	{
		string result = string.Empty;
		int count = userPicker.ResolvedEntities.Count;
		if (count >= 1)
		{
			PickerEntity pickerEntity = null;
			pickerEntity = (PickerEntity)userPicker.ResolvedEntities[0];
			if (pickerEntity != null)
			{
				result = pickerEntity.Key;
			}
		}
		return result;
	}

	protected void ValidateLinkUrl(object source, ServerValidateEventArgs args)
	{
		string text = args.Value;
		try
		{
			text = SummaryLinkInputValidator.TrimAndValidateLinkUrl(text);
			LinkUrlPickerTextbox.Text = text;
		}
		catch (ArgumentException ex)
		{
			linkUrlCustomValidator.ErrorMessage = ex.Message;
			LinkUrlPickerTextbox.Text = text;
			args.IsValid = false;
		}
	}

	protected void ValidateImageUrl(object source, ServerValidateEventArgs args)
	{
		string text = args.Value;
		try
		{
			text = SummaryLinkInputValidator.TrimAndValidateImageUrl(text);
			ImageUrlPickerTextBox.Text = text;
		}
		catch (ArgumentException ex)
		{
			imageUrlCustomValidator.ErrorMessage = ex.Message;
			ImageUrlPickerTextBox.Text = text;
			args.IsValid = false;
		}
	}

	protected void ValidateDescription(object source, ServerValidateEventArgs args)
	{
		string text = args.Value;
		try
		{
			text = SummaryLinkInputValidator.TrimAndValidateDescription(text);
			descriptionTextBox.Text = text;
		}
		catch (ArgumentException ex)
		{
			descriptionCustomValidator.Text = SPHttpUtility.HtmlEncode(ex.Message);
			descriptionTextBox.Text = text;
			args.IsValid = false;
		}
	}

	private void registerForEvents()
	{
		ULS.SendTraceTag(913273718u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditLink.registerForEvents");
		if (Page.Master is DialogMaster dialogMaster)
		{
			dialogMaster.OkButton.Click += BtnCmsSlwpAddEditLinkOkClick;
			if (SPUtility.IsCompatibilityLevel15Up)
			{
				dialogMaster.StrictMode = true;
			}
		}
	}

	protected void BtnCmsSlwpAddEditLinkOkClick(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			ULS.SendTraceTag(913273719u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CmsSlwpAddEditLink: Page.IsValid is false");
			return;
		}
		isReturningValue = true;
		string text = SPHttpUtility.EcmaScriptStringLiteralEncode(getReturnValue());
		string text2 = null;
		SPPageContentManager.RegisterClientScriptBlock(script: (SPUtility.ContextCompatibilityLevel >= 15) ? ("var modalDialog = SP.UI.ModalDialog.get_childDialog();if(modalDialog !== \"undefined\" && modalDialog != null) {modalDialog.set_returnValue('" + text + "');modalDialog.close(SP.UI.DialogResult.OK); }") : ("setModalDialogReturnValue(window,'" + text + "'); window.close(); "), page: Page, type: typeof(CmsSlwpAddEditLink), key: "CmsSlwpAddEditLink");
	}

	private string getReturnValue()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("SLWP_PARAM");
		if (mode == Mode.Add)
		{
			stringBuilder.Append(";Action=AddLink");
		}
		else
		{
			stringBuilder.Append(";Action=EditLink");
			stringBuilder.Append(";LinkId=" + SPHttpUtility.UrlKeyValueEncode(linkId));
		}
		if (personLinkRadio.Checked)
		{
			stringBuilder.Append(";LoginName=" + SPHttpUtility.UrlKeyValueEncode(getLoginName()));
			stringBuilder.Append(";SipAddress=" + SPHttpUtility.UrlKeyValueEncode(sipAddressHiddenField.Value));
		}
		else
		{
			stringBuilder.Append(";LoginName=");
			stringBuilder.Append(";SipAddress=");
		}
		stringBuilder.Append(";Title=" + SPHttpUtility.UrlKeyValueEncode(titleTextBox.Text));
		stringBuilder.Append(";Description=" + SPHttpUtility.UrlKeyValueEncode(descriptionTextBox.Text));
		stringBuilder.Append(";LinkUrl=" + SPHttpUtility.UrlKeyValueEncode(LinkUrlPickerTextbox.Text));
		stringBuilder.Append(";LinkToolTip=" + SPHttpUtility.UrlKeyValueEncode(toolTipTextBox.Text));
		stringBuilder.Append(";ImageUrl=" + SPHttpUtility.UrlKeyValueEncode(ImageUrlPickerTextBox.Text));
		stringBuilder.Append(";ImageAltText=" + SPHttpUtility.UrlKeyValueEncode(imageAltTextTextBox.Text));
		string keyOrValueToEncode = base.Request.Form["groupDropDown"];
		stringBuilder.Append(";Group=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode));
		string keyOrValueToEncode2 = base.Request.Form["styleDropDown"];
		stringBuilder.Append(";Style=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode2));
		stringBuilder.Append(";OpenInNewWindow=" + SPHttpUtility.UrlKeyValueEncode(openInNewWindowCheckBox.Checked.ToString(CultureInfo.InvariantCulture)));
		return stringBuilder.ToString();
	}
}
