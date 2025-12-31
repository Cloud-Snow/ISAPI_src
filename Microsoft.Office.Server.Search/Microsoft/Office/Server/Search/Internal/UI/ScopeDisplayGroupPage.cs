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
public class ScopeDisplayGroupPage : ScopesPageBase
{
	private enum PageAction
	{
		Create,
		Edit
	}

	private struct ScopesTableRow
	{
		public InputFormCheckBox displayCheckBox;

		public InputFormLabel scopeNameLabel;

		public InputFormDropDownList positionDropDownList;

		public TextBox scopeIdHiddenTextBox;
	}

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected TextBox scopeIdsHiddenTextBox;

	protected PageLevelError pageLevelError;

	protected InputFormTextBox titleTextBox;

	protected InputFormTextBox descriptionTextBox;

	protected InputFormTable scopeBoxesTable;

	protected InputFormDropDownList defaultScopeDropDown;

	protected InputFormConfirmButtonAtBottom deleteButton;

	protected InputFormButtonAtBottom okButton;

	protected InputFormClientButtonAtBottom cancelButton;

	protected BreadcrumbSection breadcrumbs;

	private PageAction action;

	private ScopeDisplayGroup group;

	private List<ScopesTableRow> scopesTable;

	private int cAvailableScopes;

	private List<Scope> chosenScopes;

	private List<Scope> unchosenScopes;

	private Scope defaultScope;

	private bool error;

	private bool fSiteSettingsUpgraded;

	public ScopeDisplayGroupPage()
	{
		group = null;
		scopesTable = null;
		defaultScope = null;
		error = false;
	}

	protected void Page_Load(object sender, EventArgs e)
	{
		try
		{
			SiteSettings siteSettings = new SiteSettings(SPContext.Current.Site);
			if (siteSettings.GetUpgradeStatus() == SiteSettingsUpgradeStatus.UpgradeComplete)
			{
				fSiteSettingsUpgraded = true;
			}
			string text = base.Request.QueryString["group"];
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
					int id = int.Parse(text, CultureInfo.InvariantCulture);
					group = base.ScopesManager.GetDisplayGroup(new Uri(SPContext.Current.Site.Url), id);
					if (group == null)
					{
						DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.ScopeDisplayGroup_Error_GroupNotFound_FormatText, text), canRetry: false);
						error = true;
						return;
					}
				}
				catch (FormatException)
				{
					DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.ScopeDisplayGroup_Error_GroupNotFound_FormatText, text), canRetry: false);
					error = true;
					return;
				}
				catch (ArgumentException)
				{
					DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.FormatString(LocStringId.ScopeDisplayGroup_Error_GroupNotFound_FormatText, text), canRetry: false);
					error = true;
					return;
				}
				action = PageAction.Edit;
			}
			List<Scope> list = new List<Scope>();
			foreach (Scope sharedScope in base.ScopesManager.GetSharedScopes())
			{
				if (sharedScope.DisplayInAdminUI)
				{
					list.Add(sharedScope);
				}
			}
			foreach (Scope item in base.ScopesManager.GetScopesForSite(new Uri(SPContext.Current.Site.Url)))
			{
				if (item.DisplayInAdminUI)
				{
					list.Add(item);
				}
			}
			cAvailableScopes = list.Count;
			chosenScopes = new List<Scope>();
			if (!base.IsPostBack)
			{
				string valueToEncode = string.Empty;
				if (action == PageAction.Create)
				{
					valueToEncode = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeDisplayGroup_Create_PageTitle_Text);
				}
				if (PageAction.Edit == action)
				{
					valueToEncode = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeDisplayGroup_Edit_PageTitle_Text);
					titleTextBox.Text = group.Name;
					descriptionTextBox.Text = group.Description;
					deleteButton.Visible = true;
					deleteButton.Enabled = !group.IsUndeletable;
					defaultScope = group.Default;
				}
				valueToEncode = SPHttpUtility.HtmlEncode(valueToEncode);
				pageTitle.Text = valueToEncode;
				pageHeader.Text = valueToEncode;
				if (PageAction.Edit == action)
				{
					foreach (Scope item2 in group)
					{
						if (item2.DisplayInAdminUI)
						{
							chosenScopes.Add(item2);
						}
						list.Remove(item2);
					}
				}
			}
			else
			{
				string text2 = scopeIdsHiddenTextBox.Text;
				string[] array = text2.Split(';');
				foreach (string text3 in array)
				{
					if (!string.IsNullOrEmpty(text3))
					{
						int id2 = int.Parse(text3, NumberFormatInfo.CurrentInfo);
						Scope scope4 = base.ScopesManager.AllScopes[id2];
						if (scope4 != null)
						{
							chosenScopes.Add(scope4);
							list.Remove(scope4);
						}
					}
				}
				string selectedValue = defaultScopeDropDown.SelectedValue;
				if (!string.IsNullOrEmpty(selectedValue))
				{
					int id2 = int.Parse(selectedValue, NumberFormatInfo.CurrentInfo);
					defaultScope = base.ScopesManager.AllScopes[id2];
				}
			}
			unchosenScopes = list;
			scopesTable = new List<ScopesTableRow>();
			for (int j = 0; j < cAvailableScopes; j++)
			{
				scopesTable.Add(CreateScopesTableRow(j));
			}
			foreach (ScopesTableRow item3 in scopesTable)
			{
				scopeBoxesTable.Controls.Add(item3.scopeIdHiddenTextBox);
				InputFormTableRow inputFormTableRow = new InputFormTableRow();
				InputFormTableData inputFormTableData = new InputFormTableData();
				inputFormTableData.Controls.Add(item3.displayCheckBox);
				inputFormTableRow.Controls.Add(inputFormTableData);
				inputFormTableData = new InputFormTableData();
				inputFormTableData.Controls.Add(item3.scopeNameLabel);
				inputFormTableRow.Controls.Add(inputFormTableData);
				inputFormTableData = new InputFormTableData();
				inputFormTableData.Controls.Add(item3.positionDropDownList);
				inputFormTableRow.Controls.Add(inputFormTableData);
				scopeBoxesTable.Controls.Add(inputFormTableRow);
			}
			CreateClientScript();
			AttachClientScriptToControls();
			if (action == PageAction.Create)
			{
				AddBreadcrumbs(breadcrumbs, ScopesPageType.AddScopeDisplayGroup, 0);
			}
			else
			{
				AddBreadcrumbs(breadcrumbs, ScopesPageType.EditScopeDisplayGroup, 0);
			}
			deleteButton.Click += DeleteButtonClick;
			okButton.Click += OkButtonClick;
			if (fSiteSettingsUpgraded)
			{
				deleteButton.Visible = false;
				DisableControls();
			}
		}
		catch (UnauthorizedAccessException ex3)
		{
			SPUtility.HandleAccessDenied(ex3);
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (error)
		{
			return;
		}
		bool flag = false;
		int num = 0;
		defaultScopeDropDown.Items.Clear();
		foreach (Scope chosenScope in chosenScopes)
		{
			ScopesTableRow scopesTableRow = scopesTable[num];
			scopesTableRow.displayCheckBox.Checked = true;
			scopesTableRow.displayCheckBox.Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name) + ":" + chosenScope.Name);
			scopesTableRow.scopeNameLabel.Enabled = true;
			scopesTableRow.scopeNameLabel.LabelText = chosenScope.Name;
			scopesTableRow.positionDropDownList.Enabled = true;
			scopesTableRow.positionDropDownList.Items.Clear();
			for (int i = 1; i <= chosenScopes.Count; i++)
			{
				scopesTableRow.positionDropDownList.Items.Add(new ListItem(i.ToString(NumberFormatInfo.CurrentInfo)));
			}
			scopesTableRow.positionDropDownList.SelectedIndex = num;
			scopesTableRow.scopeIdHiddenTextBox.Text = chosenScope.ID.ToString(CultureInfo.CurrentCulture);
			defaultScopeDropDown.Items.Add(new ListItem(chosenScope.Name, chosenScope.ID.ToString(NumberFormatInfo.CurrentInfo)));
			if (chosenScope == defaultScope)
			{
				defaultScopeDropDown.SelectedIndex = num;
				flag = true;
			}
			num++;
			scopesTableRow.positionDropDownList.Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name) + ":" + chosenScope.Name);
		}
		if (!flag && num > 0)
		{
			defaultScopeDropDown.SelectedIndex = 0;
		}
		foreach (Scope unchosenScope in unchosenScopes)
		{
			ScopesTableRow scopesTableRow2 = scopesTable[num];
			scopesTableRow2.displayCheckBox.Checked = false;
			scopesTableRow2.displayCheckBox.Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name) + ":" + unchosenScope.Name);
			scopesTableRow2.scopeNameLabel.Enabled = false;
			scopesTableRow2.scopeNameLabel.LabelText = unchosenScope.Name;
			scopesTableRow2.positionDropDownList.Enabled = false;
			scopesTableRow2.positionDropDownList.Items.Clear();
			scopesTableRow2.positionDropDownList.Attributes.Add("title", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scope_Name) + ":" + unchosenScope.Name);
			scopesTableRow2.scopeIdHiddenTextBox.Text = unchosenScope.ID.ToString(CultureInfo.CurrentCulture);
			num++;
		}
	}

	private void DisableControls()
	{
		titleTextBox.Enabled = false;
		descriptionTextBox.Enabled = false;
		if (scopesTable != null)
		{
			foreach (ScopesTableRow item in scopesTable)
			{
				item.displayCheckBox.Enabled = false;
				item.scopeNameLabel.Enabled = false;
				item.positionDropDownList.Enabled = false;
			}
		}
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

	private static ScopesTableRow CreateScopesTableRow(int index)
	{
		ScopesTableRow result = default(ScopesTableRow);
		result.displayCheckBox = new InputFormCheckBox();
		result.displayCheckBox.ID = "cb-" + index;
		result.displayCheckBox.Enabled = true;
		result.displayCheckBox.AutoPostBack = true;
		result.displayCheckBox.Attributes.Add("OnClick", "OnCheckBoxClick(" + index + ");OnPostBack()");
		result.scopeNameLabel = new InputFormLabel();
		result.scopeNameLabel.ID = "sn-" + index;
		result.positionDropDownList = new InputFormDropDownList();
		result.positionDropDownList.ID = "dd-" + index;
		result.positionDropDownList.Width = new Unit(4.0, UnitType.Em);
		result.positionDropDownList.AutoPostBack = true;
		result.positionDropDownList.Attributes.Add("onchange", "OnDropDownSelect(" + index + ");OnPostBack()");
		result.scopeIdHiddenTextBox = new TextBox();
		result.scopeIdHiddenTextBox.ID = "id-" + index;
		result.scopeIdHiddenTextBox.Style.Add("display", "none");
		return result;
	}

	private void CreateClientScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n<script language=\"javascript\">\r\n    function OnPostBack() {\r\n        var scopeIds = document.getElementById('<prefix>scopeIdsHiddenTextBox');\r\n        scopeIds.value = '';\r\n        var defaultScopeId = document.getElementById('<prefix>defaultScopeIdHiddenTextBox');\r\n        defaultScopeId.value = '';\r\n        var i = 0;\r\n        while (1) {\r\n            var scopeIdBoxName = '<prefix>id-' + i;\r\n            var scopeIdBox = document.getElementById(scopeIdBoxName);\r\n            if (scopeIdBox == null) {\r\n                break;\r\n            }\r\n            if (document.getElementById('<prefix>cb-' + i).checked) {\r\n                scopeIds.value += scopeIdBox.value + ';';\r\n            }\r\n            ++i;\r\n        }\r\n    }\r\n    \r\n    function SwitchRows(r1, r2) {\r\n        var cb = document.getElementById('<prefix>cb-' + r1).checked;\r\n        document.getElementById('<prefix>cb-' + r1).checked = document.getElementById('<prefix>cb-' + r2).checked;\r\n        document.getElementById('<prefix>cb-' + r2).checked = cb;\r\n\r\n        var id = document.getElementById('<prefix>id-' + r1).value;\r\n        document.getElementById('<prefix>id-' + r1).value = document.getElementById('<prefix>id-' + r2).value;\r\n        document.getElementById('<prefix>id-' + r2).value = id;\r\n    }\r\n\r\n    function OnCheckBoxClick(r) {\r\n        OnPostBack();\r\n    }\r\n\r\n    function OnDropDownSelect(r) {\r\n        var rNew = document.getElementById('<prefix>dd-' + r).selectedIndex;\r\n        while (r > rNew) {\r\n            SwitchRows(r, r - 1);\r\n            --r;\r\n        }\r\n        while (r < rNew) {\r\n            SwitchRows(r, r + 1);\r\n            ++r;\r\n        }\r\n    }\r\n</script>");
		string clientID = scopeIdsHiddenTextBox.ClientID;
		string scriptLiteralToEncode = clientID.Replace("scopeIdsHiddenTextBox", "");
		_ = scopesTable.Count;
		_ = 0;
		string script = stringBuilder.ToString().Replace("<prefix>", SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode)).ToString();
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__Reordering__", script);
		stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n<script language=\"javascript\">\r\n    function Cancel() {\r\n        window.location = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(GetResultingPageUri().ToString()));
		stringBuilder.Append("';\r\n    }\r\n</script>");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__Cancel__", stringBuilder.ToString());
	}

	private static void RedirectToResultingPage()
	{
		SPUtility.Redirect(GetResultingPageUri().ToString(), SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private static Uri GetResultingPageUri()
	{
		return new Uri("listdisplaygroups.aspx", UriKind.Relative);
	}

	private void AttachClientScriptToControls()
	{
		cancelButton.ClientOnClickScript = "Cancel(); return false";
		okButton.OnClientClick = "OnPostBack()";
	}

	private void DeleteButtonClick(object sender, EventArgs e)
	{
		group.Delete();
		RedirectToResultingPage();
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
			if (action == PageAction.Create)
			{
				group = base.ScopesManager.AllDisplayGroups.Create(titleTextBox.Text, descriptionTextBox.Text, new Uri(SPContext.Current.Site.Url), displayInAdminUI: true);
			}
			else
			{
				group.Name = titleTextBox.Text;
				group.Description = descriptionTextBox.Text;
			}
			group.Clear();
			foreach (Scope chosenScope in chosenScopes)
			{
				group.Add(chosenScope);
			}
			if (defaultScope != null)
			{
				group.Default = defaultScope;
			}
			group.Update();
			RedirectToResultingPage();
		}
		catch (Exception ex)
		{
			DisplayError(Microsoft.Office.Server.Search.Administration.ScopesUtilities.ComputeUiErrorMessage(LocStringId.Scopes_Error_CouldNotSave_FormatText, ex), canRetry: true);
		}
	}
}
