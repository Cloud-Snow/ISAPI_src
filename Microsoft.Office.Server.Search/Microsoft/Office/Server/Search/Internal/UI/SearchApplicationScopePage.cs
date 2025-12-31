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
public class SearchApplicationScopePage : SearchApplicationScopesPageBase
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

	private PageAction action;

	private Scope scope;

	public SearchApplicationScopePage()
	{
		scope = null;
	}

	private void Page_Load(object sender, EventArgs e)
	{
		try
		{
			string text = base.Request.QueryString["scope"];
			if (text == null)
			{
				action = PageAction.Create;
			}
			else
			{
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
					parentUrlHiddenTextBox.Text = FormatPageUrlWithSSAId("viewscopes.aspx");
				}
				displayGroupsSection.Visible = false;
				string empty = string.Empty;
				if (action == PageAction.Create)
				{
					empty = string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Scope_Create_Central_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name });
					contactTextBox.Text = HttpContext.Current.User.Identity.Name;
					useDefaultRadioButton.Checked = true;
					specifyPageRadioButton.Checked = false;
					PreFillProvisionValues(base.Request.QueryString["addtitle"], base.Request.QueryString["adddesc"], base.Request.QueryString["addresultspage"]);
					if (!string.IsNullOrEmpty(base.Request.QueryString["returnToList"]))
					{
						parentUrlHiddenTextBox.Text = FormatPageUrlWithSSAId("viewscopes.aspx");
					}
				}
				else
				{
					empty = string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Scope_Edit_Central_PageTitle_Text), new object[1] { base.ScopesManager.SearchApplicationDisplayName });
					contactTextBox.Text = scope.LastModifiedBy;
					PreFillProvisionValues(scope.Name, scope.Description, scope.AlternateResultsPage);
					deleteButton.Visible = true;
					if (!scope.CanBeDeleted)
					{
						deleteButton.Enabled = false;
					}
				}
				empty = SPHttpUtility.HtmlEncode(empty);
				pageTitle.Text = empty;
				pageHeader.Text = empty;
			}
			targetResultsPageTextBox.Enabled = !useDefaultRadioButton.Checked;
			targetResultsPageRequiredValidator.Enabled = true;
			titleTextBox.Focus();
			CreateClientScript();
			AttachClientScriptToControls();
			deleteButton.Click += DeleteButtonClick;
			okButton.Click += OkButtonClick;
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

	private void DisplayError(string message, bool canRetry)
	{
		pageLevelError.ErrorText = message;
		if (!canRetry)
		{
			titleTextBox.Enabled = false;
			descriptionTextBox.Enabled = false;
			contactTextBox.Enabled = false;
			useDefaultRadioButton.Enabled = false;
			targetResultsPageTextBox.Enabled = false;
			deleteButton.Enabled = false;
			okButton.Enabled = false;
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
		SPUtility.Redirect(FormatPageUrlWithSSAId("viewscopes.aspx"), SPRedirectFlags.Static, HttpContext.Current);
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
					scope = base.ScopesManager.AllScopes.Create(titleTextBox.Text, descriptionTextBox.Text, null, displayInAdminUI: true, specifyPageRadioButton.Checked ? targetResultsPageTextBox.Text : null, ScopeCompilationType.AlwaysCompile);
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
			if (SPUtility.RedirectValidate(parentUrlHiddenTextBox.Text, HttpContext.Current))
			{
				SPUtility.Redirect(parentUrlHiddenTextBox.Text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			else
			{
				SPUtility.Redirect(FormatPageUrlWithSSAId("viewscopes.aspx"), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
		}
		catch (Exception ex4)
		{
			DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.Scopes_Error_CouldNotSave_FormatText, ex4.Message), canRetry: true);
		}
	}
}
