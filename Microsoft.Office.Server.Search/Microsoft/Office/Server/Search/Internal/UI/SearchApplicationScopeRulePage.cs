using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchApplicationScopeRulePage : SearchApplicationScopesPageBase
{
	private enum PageAction
	{
		Create,
		Edit
	}

	private enum PageType
	{
		None,
		WebAddress,
		PropertyQuery,
		ContentSource,
		AllContent
	}

	private enum WebAddressType
	{
		Folder,
		HostName,
		Domain
	}

	private const int ContentSourcePid = 315;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected TextBox parentUrlHiddenTextBox;

	protected PageLevelError pageLevelError;

	protected InputFormRadioButton webAddressRadioButton;

	protected InputFormRadioButton propertyQueryRadioButton;

	protected InputFormRadioButton contentSourceRadioButton;

	protected InputFormRadioButton allContentRadioButton;

	protected InputFormSection webAddressSection;

	protected InputFormRadioButton folderRadioButton;

	protected InputFormTextBox folderTextBox;

	protected InputFormRequiredFieldValidator folderTextBoxValidator;

	protected InputFormStringTypeValidator folderTextBoxUrlValidator;

	protected InputFormRadioButton hostNameRadioButton;

	protected InputFormTextBox hostNameTextBox;

	protected InputFormRequiredFieldValidator hostNameTextBoxValidator;

	protected InputFormRadioButton domainRadioButton;

	protected InputFormTextBox domainTextBox;

	protected InputFormRequiredFieldValidator domainTextBoxValidator;

	protected InputFormSection propertyQuerySection;

	protected InputFormSectionHelpText properyQueryHelpText;

	protected InputFormDropDownList scopablePropertiesDropDown;

	protected InputFormTextBox valueTextBox;

	protected InputFormSection contentSourceSection;

	protected InputFormDropDownList contentSourcesDropDown;

	protected InputFormSection scopeWideFilterSection;

	protected InputFormRadioButton includeRadioButton;

	protected InputFormRadioButton requireRadioButton;

	protected InputFormRadioButton excludeRadioButton;

	protected InputFormConfirmButtonAtBottom deleteButton;

	protected InputFormButtonAtBottom okButton;

	protected InputFormClientButtonAtBottom cancelButton;

	protected BreadcrumbSection breadcrumbs;

	private PageAction action;

	private PageType type;

	private WebAddressType webAddressType;

	private Scope scope;

	private ScopeRule rule;

	public SearchApplicationScopeRulePage()
	{
		type = PageType.None;
		scope = null;
		rule = null;
	}

	private void Page_Load(object sender, EventArgs e)
	{
		setControlTooltips();
		try
		{
			string text = base.Request.QueryString["scope"];
			if (text == null)
			{
				DisplayError(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_Error_ScopeNotSpecified_Text), canRetry: false);
				return;
			}
			try
			{
				int id = int.Parse(text, NumberFormatInfo.CurrentInfo);
				scope = base.ScopesManager.AllScopes[id];
				if (!scope.DisplayInAdminUI)
				{
					DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.Scope_Error_ScopeNotFound_FormatText, text), canRetry: false);
					return;
				}
			}
			catch (KeyNotFoundException)
			{
				DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.Scope_Error_ScopeNotFound_FormatText, text), canRetry: false);
				return;
			}
			text = base.Request.QueryString["rule"];
			if (text == null)
			{
				action = PageAction.Create;
			}
			else
			{
				try
				{
					int id2 = int.Parse(text, NumberFormatInfo.CurrentInfo);
					rule = scope.Rules[id2];
				}
				catch (KeyNotFoundException)
				{
					DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.ScopeRule_Error_RuleNotFound_FormatText, text), canRetry: false);
					return;
				}
				action = PageAction.Edit;
			}
			if (!base.IsPostBack)
			{
				Uri urlReferrer = HttpContext.Current.Request.UrlReferrer;
				if (null != urlReferrer && SPUtility.RedirectValidate(urlReferrer.ToString(), HttpContext.Current))
				{
					parentUrlHiddenTextBox.Text = urlReferrer.ToString();
				}
				else
				{
					parentUrlHiddenTextBox.Text = FormatPageUrlWithSSAId("viewscopesettings.aspx") + "&scope=" + scope.ID;
				}
				string valueToEncode = ((action != PageAction.Create) ? string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_Edit_Central_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }) : string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_Add_Central_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
				valueToEncode = SPHttpUtility.HtmlEncode(valueToEncode);
				pageTitle.Text = valueToEncode;
				pageHeader.Text = valueToEncode;
				foreach (KeyValuePair<int, ManagedPropertyInfo> item in base.ScopesManager.ManagedPropertiesById)
				{
					ManagedPropertyInfo value = item.Value;
					if (value.Pid != 315 && value.EnabledForScoping)
					{
						scopablePropertiesDropDown.Items.Add(new ListItem(value.Name, value.Pid.ToString(NumberFormatInfo.CurrentInfo)));
					}
				}
				foreach (string contentSourceName in base.ScopesManager.GetContentSourceNames())
				{
					contentSourcesDropDown.Items.Add(new ListItem(contentSourceName));
				}
				allContentRadioButton.Checked = false;
				propertyQueryRadioButton.Checked = false;
				webAddressRadioButton.Checked = false;
				webAddressType = WebAddressType.Folder;
				webAddressRadioButton.Enabled = false;
				propertyQueryRadioButton.Enabled = false;
				contentSourceRadioButton.Enabled = false;
				contentSourceRadioButton.Visible = true;
				allContentRadioButton.Enabled = false;
				includeRadioButton.Checked = false;
				requireRadioButton.Checked = false;
				excludeRadioButton.Checked = false;
				if (rule != null)
				{
					string matchingValue = string.Empty;
					UrlScopeRule urlScopeRule = rule as UrlScopeRule;
					UrlScopeRuleType urlScopeRuleType = UrlScopeRuleType.HostName;
					if (urlScopeRule != null)
					{
						urlScopeRuleType = urlScopeRule.UrlRuleType;
						matchingValue = urlScopeRule.MatchingString;
					}
					PropertyQueryScopeRule propertyQueryScopeRule = rule as PropertyQueryScopeRule;
					ManagedPropertyInfo managedProp = null;
					if (propertyQueryScopeRule != null)
					{
						managedProp = propertyQueryScopeRule.Property;
						matchingValue = propertyQueryScopeRule.Value;
					}
					PreFillProvisionValues(rule.RuleType, urlScopeRuleType, managedProp, matchingValue, rule.FilterBehavior);
				}
			}
			properyQueryHelpText.Text = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_PropertyQuery_Help_Text), new object[1] { Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedProperty_Scopes_Allow_Label) });
			DeducePageTypeFromRadioButtonSettings();
			AdjustVisibilityOfSections();
			DeduceWebAddressTypeFromRadioButtonSettings();
			AdjustEnablementOfWebAddressFields();
			CreateClientScript();
			AttachClientScriptToControls();
			if (action == PageAction.Create)
			{
				AddBreadcrumbs(breadcrumbs, SSAScopesPageType.AddRule, scope.ID);
			}
			else
			{
				AddBreadcrumbs(breadcrumbs, SSAScopesPageType.EditRule, scope.ID);
			}
			deleteButton.Click += DeleteButtonClick;
			okButton.Click += OkButtonClick;
			okButton.Enabled = true;
			deleteButton.Visible = false;
			includeRadioButton.Enabled = false;
			requireRadioButton.Enabled = false;
			excludeRadioButton.Enabled = false;
			domainTextBox.Enabled = false;
			folderTextBox.Enabled = false;
			hostNameTextBox.Enabled = false;
			scopablePropertiesDropDown.Enabled = false;
			valueTextBox.Enabled = false;
			contentSourcesDropDown.Enabled = false;
		}
		catch (UnauthorizedAccessException ex3)
		{
			SPUtility.HandleAccessDenied(ex3);
		}
	}

	private void PreFillProvisionValues(ScopeRuleType scopeRuleType, UrlScopeRuleType urlScopeRuleType, ManagedPropertyInfo managedProp, string matchingValue, ScopeRuleFilterBehavior scopeRuleFilterBehavior)
	{
		switch (scopeRuleType)
		{
		case ScopeRuleType.AllContent:
			type = PageType.AllContent;
			allContentRadioButton.Checked = true;
			break;
		case ScopeRuleType.PropertyQuery:
			if (managedProp != null)
			{
				if (315 == managedProp.Pid)
				{
					type = PageType.ContentSource;
					contentSourceRadioButton.Checked = true;
					int num = 0;
					foreach (ListItem item in contentSourcesDropDown.Items)
					{
						if (item.Text == matchingValue)
						{
							contentSourcesDropDown.SelectedIndex = num;
							break;
						}
						num++;
					}
					break;
				}
				type = PageType.PropertyQuery;
				propertyQueryRadioButton.Checked = true;
				valueTextBox.Text = matchingValue;
				int num2 = 0;
				foreach (ListItem item2 in scopablePropertiesDropDown.Items)
				{
					if (managedProp.Name == item2.Text)
					{
						scopablePropertiesDropDown.SelectedIndex = num2;
						break;
					}
					num2++;
				}
			}
			else
			{
				propertyQueryRadioButton.Checked = true;
				valueTextBox.Text = matchingValue;
			}
			break;
		case ScopeRuleType.Url:
			type = PageType.WebAddress;
			webAddressRadioButton.Checked = true;
			folderRadioButton.Checked = false;
			hostNameRadioButton.Checked = false;
			domainRadioButton.Checked = false;
			switch (urlScopeRuleType)
			{
			case UrlScopeRuleType.Folder:
				webAddressType = WebAddressType.Folder;
				folderRadioButton.Checked = true;
				folderTextBox.Text = matchingValue;
				break;
			case UrlScopeRuleType.HostName:
				webAddressType = WebAddressType.HostName;
				hostNameRadioButton.Checked = true;
				hostNameTextBox.Text = matchingValue;
				break;
			case UrlScopeRuleType.Domain:
				webAddressType = WebAddressType.Domain;
				domainRadioButton.Checked = true;
				domainTextBox.Text = matchingValue;
				break;
			}
			break;
		}
		switch (scopeRuleFilterBehavior)
		{
		case ScopeRuleFilterBehavior.Include:
			includeRadioButton.Checked = true;
			break;
		case ScopeRuleFilterBehavior.Require:
			requireRadioButton.Checked = true;
			break;
		case ScopeRuleFilterBehavior.Exclude:
			excludeRadioButton.Checked = true;
			break;
		}
	}

	private void DisplayError(string message, bool canRetry)
	{
		pageLevelError.ErrorText = message;
		if (!canRetry)
		{
			webAddressRadioButton.Enabled = false;
			propertyQueryRadioButton.Enabled = false;
			contentSourceRadioButton.Enabled = false;
			allContentRadioButton.Enabled = false;
			folderRadioButton.Enabled = false;
			folderTextBox.Enabled = false;
			hostNameRadioButton.Enabled = false;
			hostNameTextBox.Enabled = false;
			domainRadioButton.Enabled = false;
			domainTextBox.Enabled = false;
			scopablePropertiesDropDown.Enabled = false;
			valueTextBox.Enabled = false;
			contentSourcesDropDown.Enabled = false;
			includeRadioButton.Enabled = false;
			requireRadioButton.Enabled = false;
			excludeRadioButton.Enabled = false;
		}
	}

	private void CreateClientScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                    <script language=\"javascript\">\r\n                        function Cancel()\r\n                        {\r\n                            window.location = document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(parentUrlHiddenTextBox.ClientID));
		stringBuilder.Append("').value;\r\n                        }\r\n                    </script>");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__Cancel__", stringBuilder.ToString());
	}

	private void AttachClientScriptToControls()
	{
		cancelButton.ClientOnClickScript = "Cancel(); return false";
	}

	private void FocusOnControlUsingJavaScript(WebControl control)
	{
		string key = "__FOCUS_ON_LOAD__";
		if (!Page.ClientScript.IsStartupScriptRegistered(GetType(), key))
		{
			Page.ClientScript.RegisterStartupScript(GetType(), key, "<script type=\"text/javascript\">\ndocument.getElementById('" + control.ClientID + "').focus();\n</script>");
		}
	}

	private void DeducePageTypeFromRadioButtonSettings()
	{
		InputFormRadioButton inputFormRadioButton = null;
		if (webAddressRadioButton.Checked)
		{
			type = PageType.WebAddress;
			inputFormRadioButton = webAddressRadioButton;
		}
		else if (propertyQueryRadioButton.Checked)
		{
			type = PageType.PropertyQuery;
			inputFormRadioButton = propertyQueryRadioButton;
		}
		else if (contentSourceRadioButton.Checked)
		{
			type = PageType.ContentSource;
			inputFormRadioButton = contentSourceRadioButton;
		}
		else if (allContentRadioButton.Checked)
		{
			type = PageType.AllContent;
			inputFormRadioButton = allContentRadioButton;
		}
		else
		{
			type = PageType.None;
		}
		if (!type.Equals(ViewState["type"]))
		{
			ViewState["type"] = type;
			if (inputFormRadioButton != null)
			{
				FocusOnControlUsingJavaScript(inputFormRadioButton);
			}
		}
	}

	private void DeduceWebAddressTypeFromRadioButtonSettings()
	{
		InputFormRadioButton inputFormRadioButton = null;
		if (folderRadioButton.Checked)
		{
			webAddressType = WebAddressType.Folder;
			inputFormRadioButton = folderRadioButton;
		}
		else if (hostNameRadioButton.Checked)
		{
			webAddressType = WebAddressType.HostName;
			inputFormRadioButton = hostNameRadioButton;
		}
		else if (domainRadioButton.Checked)
		{
			webAddressType = WebAddressType.Domain;
			inputFormRadioButton = domainRadioButton;
		}
		if (!webAddressType.Equals(ViewState["webAddressType"]))
		{
			ViewState["webAddressType"] = webAddressType;
			if (inputFormRadioButton != null)
			{
				FocusOnControlUsingJavaScript(inputFormRadioButton);
			}
		}
	}

	private void AdjustVisibilityOfSections()
	{
		webAddressSection.Visible = false;
		propertyQuerySection.Visible = false;
		contentSourceSection.Visible = false;
		scopeWideFilterSection.Visible = true;
		folderTextBoxValidator.Enabled = false;
		hostNameTextBoxValidator.Enabled = false;
		domainTextBoxValidator.Enabled = false;
		okButton.Enabled = true;
		switch (type)
		{
		case PageType.WebAddress:
			webAddressSection.Visible = true;
			break;
		case PageType.PropertyQuery:
			propertyQuerySection.Visible = true;
			break;
		case PageType.ContentSource:
			contentSourceSection.Visible = true;
			break;
		case PageType.AllContent:
			scopeWideFilterSection.Visible = false;
			break;
		case PageType.None:
			okButton.Enabled = false;
			break;
		}
	}

	private void AdjustEnablementOfWebAddressFields()
	{
		folderTextBox.Enabled = false;
		folderTextBoxValidator.Enabled = false;
		folderTextBoxUrlValidator.Enabled = false;
		hostNameTextBox.Enabled = false;
		hostNameTextBoxValidator.Enabled = false;
		domainTextBox.Enabled = false;
		domainTextBoxValidator.Enabled = false;
		switch (webAddressType)
		{
		case WebAddressType.Folder:
			folderTextBox.Enabled = true;
			folderTextBoxValidator.Enabled = true;
			folderTextBoxUrlValidator.Enabled = true;
			break;
		case WebAddressType.HostName:
			hostNameTextBox.Enabled = true;
			hostNameTextBoxValidator.Enabled = true;
			break;
		case WebAddressType.Domain:
			domainTextBox.Enabled = true;
			domainTextBoxValidator.Enabled = true;
			break;
		}
	}

	private void setControlTooltips()
	{
		folderTextBox.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_WebAddress_Folder_Text);
		hostNameTextBox.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_WebAddress_HostName_Text);
		domainTextBox.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_WebAddress_Domain_Text);
		scopablePropertiesDropDown.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_PropertyQuery_PropName);
		valueTextBox.ToolTip = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeRule_PropertyQuery_PropValue);
	}

	private void DeleteButtonClick(object sender, EventArgs e)
	{
		rule.Delete();
		if (SPUtility.RedirectValidate(parentUrlHiddenTextBox.Text, HttpContext.Current))
		{
			SPUtility.Redirect(parentUrlHiddenTextBox.Text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		else
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("viewscopesettings.aspx") + "&scope=" + scope.ID, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	private void OkButtonClick(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ServerAdminValidator_Input_Page_Level_Error);
			return;
		}
		try
		{
			ScopeRuleFilterBehavior filterBehavior = ((!includeRadioButton.Checked) ? (requireRadioButton.Checked ? ScopeRuleFilterBehavior.Require : ScopeRuleFilterBehavior.Exclude) : ScopeRuleFilterBehavior.Include);
			if (action == PageAction.Create)
			{
				switch (type)
				{
				case PageType.WebAddress:
				{
					GetUrlRuleTypeAndMatchingString(out var urlRuleType, out var matchingString);
					scope.Rules.CreateUrlRule(filterBehavior, urlRuleType, matchingString);
					break;
				}
				case PageType.PropertyQuery:
				{
					ListItem selectedItem = scopablePropertiesDropDown.SelectedItem;
					scope.Rules.CreatePropertyQueryRule(filterBehavior, base.ScopesManager.ManagedPropertiesById[int.Parse(selectedItem.Value, NumberFormatInfo.CurrentInfo)], valueTextBox.Text);
					break;
				}
				case PageType.ContentSource:
					scope.Rules.CreatePropertyQueryRule(filterBehavior, base.ScopesManager.ManagedPropertiesById[315], contentSourcesDropDown.SelectedItem.Text);
					break;
				case PageType.AllContent:
					scope.Rules.CreateAllContentRule();
					break;
				}
			}
			else
			{
				switch (type)
				{
				case PageType.WebAddress:
				{
					UrlScopeRule urlScopeRule = rule as UrlScopeRule;
					urlScopeRule.FilterBehavior = filterBehavior;
					GetUrlRuleTypeAndMatchingString(out var urlRuleType2, out var matchingString2);
					urlScopeRule.UrlRuleType = urlRuleType2;
					urlScopeRule.MatchingString = matchingString2;
					break;
				}
				case PageType.PropertyQuery:
				{
					PropertyQueryScopeRule propertyQueryScopeRule = rule as PropertyQueryScopeRule;
					propertyQueryScopeRule.FilterBehavior = filterBehavior;
					ListItem selectedItem2 = scopablePropertiesDropDown.SelectedItem;
					propertyQueryScopeRule.Property = base.ScopesManager.ManagedPropertiesById[int.Parse(selectedItem2.Value, NumberFormatInfo.CurrentInfo)];
					propertyQueryScopeRule.Value = valueTextBox.Text;
					break;
				}
				case PageType.ContentSource:
				{
					PropertyQueryScopeRule propertyQueryScopeRule = rule as PropertyQueryScopeRule;
					propertyQueryScopeRule.FilterBehavior = filterBehavior;
					propertyQueryScopeRule.Value = contentSourcesDropDown.SelectedItem.Text;
					break;
				}
				}
				rule.Update();
			}
			if (SPUtility.RedirectValidate(parentUrlHiddenTextBox.Text, HttpContext.Current))
			{
				SPUtility.Redirect(parentUrlHiddenTextBox.Text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			else
			{
				SPUtility.Redirect(FormatPageUrlWithSSAId("viewscopesettings.aspx") + "&scope=" + scope.ID, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
		}
		catch (Exception ex)
		{
			DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.Scopes_Error_CouldNotSave_FormatText, ex.Message), canRetry: true);
			if (PageAction.Edit == action)
			{
				rule = rule.Parent.Rules[rule.ID];
			}
		}
	}

	private void GetUrlRuleTypeAndMatchingString(out UrlScopeRuleType urlRuleType, out string matchingString)
	{
		switch (webAddressType)
		{
		case WebAddressType.Folder:
			urlRuleType = UrlScopeRuleType.Folder;
			matchingString = folderTextBox.Text;
			break;
		case WebAddressType.HostName:
			urlRuleType = UrlScopeRuleType.HostName;
			matchingString = hostNameTextBox.Text;
			break;
		case WebAddressType.Domain:
			urlRuleType = UrlScopeRuleType.Domain;
			matchingString = domainTextBox.Text;
			break;
		default:
			urlRuleType = UrlScopeRuleType.Domain;
			matchingString = string.Empty;
			break;
		}
	}
}
