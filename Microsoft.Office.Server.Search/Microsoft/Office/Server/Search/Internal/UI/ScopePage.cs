using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ScopePage : ScopesPageBase
{
	private enum PageAction
	{
		Create,
		Edit
	}

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected TextBox parentUrlHiddenTextBox;

	protected PageLevelError pageLevelError;

	protected InputFormTextBox titleTextBox;

	protected InputFormTextBox descriptionTextBox;

	protected InputFormTextBox contactTextBox;

	protected InputFormSection displayGroupsSection;

	protected InputFormSectionFieldArea displayGroupsCheckBoxes;

	protected InputFormRadioButton useDefaultRadioButton;

	protected InputFormRadioButton specifyPageRadioButton;

	protected InputFormTextBox targetResultsPageTextBox;

	protected InputFormRequiredFieldValidator targetResultsPageRequiredValidator;

	protected InputFormConfirmButtonAtBottom deleteButton;

	protected InputFormButtonAtBottom okButton;

	protected InputFormClientButtonAtBottom cancelButton;

	protected BreadcrumbSection breadcrumbs;

	private PageAction action;

	private Scope scope;

	private Dictionary<int, InputFormCheckBox> displayGroupCheckBoxesById;

	private bool fSiteSettingsUpgraded;

	public ScopePage()
	{
		scope = null;
	}

	private void Page_Load(object sender, EventArgs e)
	{
		try
		{
			SiteSettings siteSettings = new SiteSettings(SPContext.Current.Site);
			if (siteSettings.GetUpgradeStatus() == SiteSettingsUpgradeStatus.UpgradeComplete)
			{
				fSiteSettingsUpgraded = true;
			}
			string text = base.Request.QueryString["scope"];
			if (text == null)
			{
				action = PageAction.Create;
				if (fSiteSettingsUpgraded)
				{
					DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ScopeOperationObsolete), canRetry: false);
					return;
				}
			}
			else
			{
				try
				{
					int id = int.Parse(text, NumberFormatInfo.CurrentInfo);
					scope = base.ScopesManager.AllScopes[id];
					if (scope == null || !scope.DisplayInAdminUI || (scope.IsShared && base.Web.WebTemplateId != 3))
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
				action = PageAction.Edit;
			}
			int num = 0;
			displayGroupCheckBoxesById = new Dictionary<int, InputFormCheckBox>();
			foreach (ScopeDisplayGroup item in base.ScopesManager.GetDisplayGroupsForSite(new Uri(SPContext.Current.Site.Url)))
			{
				if (item.DisplayInAdminUI)
				{
					InputFormCheckBox inputFormCheckBox = new InputFormCheckBox();
					inputFormCheckBox.Text = item.Name;
					StringBuilder stringBuilder = new StringBuilder("displayGroupCheckBox");
					stringBuilder.Append(Microsoft.Office.Server.Search.Administration.ScopesUtilities.GetDisplayGroupHtmlIDSuffix(num, item));
					inputFormCheckBox.ID = stringBuilder.ToString();
					inputFormCheckBox.IndentedControl = false;
					displayGroupCheckBoxesById.Add(item.ID, inputFormCheckBox);
					displayGroupsCheckBoxes.Controls.AddAt(num, inputFormCheckBox);
					num++;
				}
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
					parentUrlHiddenTextBox.Text = "viewscopes.aspx";
				}
				displayGroupsSection.Visible = true;
				if (PageAction.Edit == action)
				{
					foreach (KeyValuePair<int, InputFormCheckBox> item2 in displayGroupCheckBoxesById)
					{
						ScopeDisplayGroup displayGroup = base.ScopesManager.GetDisplayGroup(new Uri(SPContext.Current.Site.Url), item2.Key);
						if (displayGroup != null)
						{
							item2.Value.Checked = displayGroup.Contains(scope);
						}
					}
				}
				string empty = string.Empty;
				if (action == PageAction.Create)
				{
					empty = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Scope_Create_PageTitle_Text);
					useDefaultRadioButton.Checked = true;
					specifyPageRadioButton.Checked = false;
				}
				else
				{
					empty = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Scope_Edit_PageTitle_Text);
					PreFillProvisionValues(scope.Name, scope.Description, scope.AlternateResultsPage);
					deleteButton.Visible = true;
				}
				empty = SPHttpUtility.HtmlEncode(empty);
				pageTitle.Text = empty;
				pageHeader.Text = empty;
			}
			contactTextBox.Visible = false;
			targetResultsPageTextBox.Enabled = !useDefaultRadioButton.Checked;
			targetResultsPageRequiredValidator.Enabled = true;
			titleTextBox.Focus();
			CreateClientScript();
			AttachClientScriptToControls();
			if (action == PageAction.Create)
			{
				AddBreadcrumbs(breadcrumbs, ScopesPageType.AddScope, 0);
			}
			else
			{
				AddBreadcrumbs(breadcrumbs, ScopesPageType.EditScope, scope.ID);
			}
			deleteButton.Click += DeleteButtonClick;
			okButton.Click += OkButtonClick;
			if (fSiteSettingsUpgraded)
			{
				deleteButton.Visible = false;
				DisableControls();
			}
		}
		catch (UnauthorizedAccessException ex2)
		{
			SPUtility.HandleAccessDenied(ex2);
		}
	}

	private void PreFillProvisionValues(string title, string description, string targetResultsPage)
	{
		if (!string.IsNullOrEmpty(title))
		{
			titleTextBox.Text = title;
		}
		if (!string.IsNullOrEmpty(description))
		{
			descriptionTextBox.Text = description;
		}
		if (targetResultsPage == null)
		{
			useDefaultRadioButton.Checked = true;
			specifyPageRadioButton.Checked = false;
		}
		else
		{
			useDefaultRadioButton.Checked = false;
			specifyPageRadioButton.Checked = true;
			targetResultsPageTextBox.Text = targetResultsPage;
		}
	}

	private void DisableControls()
	{
		titleTextBox.Enabled = false;
		descriptionTextBox.Enabled = false;
		contactTextBox.Enabled = false;
		useDefaultRadioButton.Enabled = false;
		targetResultsPageTextBox.Enabled = false;
		deleteButton.Enabled = false;
		okButton.Enabled = false;
	}

	private void DisplayError(string message, bool canRetry)
	{
		pageLevelError.ErrorText = message;
		if (!canRetry)
		{
			DisableControls();
		}
	}

	private void CreateClientScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                    <script language=\"javascript\">\r\n                        function AdjustEnablementOfControls()\r\n                        {\r\n                            var hasTargetResultsUrl = document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(specifyPageRadioButton.ClientID));
		stringBuilder.Append("').checked;\r\n                            document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(targetResultsPageTextBox.ClientID));
		stringBuilder.Append("').disabled = !hasTargetResultsUrl;\r\n                        }\r\n                    </script>");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__AdjustEnablementOfButtons__", stringBuilder.ToString());
		stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                    <script language=\"javascript\">\r\n                        function Cancel()\r\n                        {\r\n                            window.location = document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(parentUrlHiddenTextBox.ClientID));
		stringBuilder.Append("').value;\r\n                        }\r\n                    </script>");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__Cancel__", stringBuilder.ToString());
	}

	private void AttachClientScriptToControls()
	{
		cancelButton.ClientOnClickScript = "Cancel(); return false";
	}

	private void DeleteButtonClick(object sender, EventArgs e)
	{
		scope.Delete();
		SPUtility.Redirect("viewscopes.aspx", SPRedirectFlags.Static, HttpContext.Current);
	}

	private void OkButtonClick(object sender, EventArgs e)
	{
		targetResultsPageRequiredValidator.Enabled = !useDefaultRadioButton.Checked;
		if (!Page.IsValid)
		{
			pageLevelError.ErrorTextLocId = LocStringId.ServerAdminValidator_Input_Page_Level_Error;
			return;
		}
		try
		{
			if (action == PageAction.Create)
			{
				try
				{
					scope = base.ScopesManager.AllScopes.Create(titleTextBox.Text, descriptionTextBox.Text, new Uri(SPContext.Current.Site.Url), displayInAdminUI: true, specifyPageRadioButton.Checked ? targetResultsPageTextBox.Text : null, ScopeCompilationType.AlwaysCompile);
				}
				catch (ArgumentOutOfRangeException)
				{
					throw;
				}
				catch (ArgumentException)
				{
					pageLevelError.ErrorTextLocId = LocStringId.Scope_Error_DuplicateNames_Text;
					return;
				}
			}
			else
			{
				scope.Name = titleTextBox.Text;
				scope.Description = descriptionTextBox.Text;
				if (specifyPageRadioButton.Checked)
				{
					scope.AlternateResultsPage = targetResultsPageTextBox.Text;
				}
				else
				{
					scope.AlternateResultsPage = null;
				}
				try
				{
					scope.Update();
				}
				catch (ArgumentException)
				{
					pageLevelError.ErrorTextLocId = LocStringId.Scope_Error_DuplicateNames_Text;
					return;
				}
			}
			foreach (KeyValuePair<int, InputFormCheckBox> item in displayGroupCheckBoxesById)
			{
				ScopeDisplayGroup displayGroup = base.ScopesManager.GetDisplayGroup(new Uri(SPContext.Current.Site.Url), item.Key);
				if (displayGroup == null)
				{
					continue;
				}
				if (item.Value.Checked)
				{
					if (!displayGroup.Contains(scope))
					{
						displayGroup.Add(scope);
					}
				}
				else if (displayGroup.Contains(scope))
				{
					displayGroup.Remove(scope);
				}
				displayGroup.Update();
			}
			if (SPUtility.RedirectValidate(parentUrlHiddenTextBox.Text, HttpContext.Current))
			{
				SPUtility.Redirect(parentUrlHiddenTextBox.Text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			else
			{
				SPUtility.Redirect("viewscopes.aspx", SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
		}
		catch (Exception ex4)
		{
			DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.ComputeUiErrorMessage(LocStringId.Scopes_Error_CouldNotSave_FormatText, ex4), canRetry: true);
		}
	}
}
