using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditUserPref : LayoutsPageBase
{
	protected InputFormCheckBox CheckBoxQuerySuggest;

	protected InputFormRadioButton RadioButtonBrowserLang;

	protected InputFormRadioButton RadioButtonPick;

	protected InputFormCheckBoxList CheckBoxListPick;

	protected DropDownList DropDownListDefaultLang;

	protected InputFormCheckBoxListValidator ValidatorCheckBoxListPick;

	protected InputFormCompareValidator ValidatorDropDownListDefaultLang;

	protected Button BtnClearHistory;

	private UserPreference Preference
	{
		get
		{
			UserPreference userPreference = ViewState["UserPreference"] as UserPreference;
			if (userPreference == null)
			{
				userPreference = UserPreference.GetUserPreference(lookupFromCache: false);
				ViewState["UserPreference"] = userPreference;
			}
			return userPreference;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack)
		{
			SPUtility.ValidateFormDigest();
		}
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(CheckBoxQuerySuggest, "CheckBoxQuerySuggest");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(RadioButtonBrowserLang, "RadioButtonBrowserLang");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(RadioButtonPick, "RadioButtonPick");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(CheckBoxListPick, "CheckBoxListPick");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(DropDownListDefaultLang, "DropDownListDefaultLang");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ValidatorCheckBoxListPick, "ValidatorCheckBoxListPick");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ValidatorDropDownListDefaultLang, "ValidatorDropDownListDefaultLang");
		if (!base.IsPostBack)
		{
			PopulateCheckBoxListPick(Preference);
			PopulateDropDownListDefaultLang(Preference);
			if (Preference != null)
			{
				CheckBoxQuerySuggest.Checked = Preference.IsSettingEnabled(UserPreference.Settings.ShowPrequerySuggestion);
				if (Preference.QueryLanguages == null || Preference.QueryLanguages.Length < 1)
				{
					RadioButtonBrowserLang.Checked = true;
					SelectUseBrowserLang(selected: true);
				}
				else
				{
					RadioButtonPick.Checked = true;
					SelectUseBrowserLang(selected: false);
				}
			}
		}
		base.OnLoad(e);
	}

	protected void CheckBoxListPick_SelectedIndexChanged(object sender, EventArgs e)
	{
		PopulateDropDownListDefaultLang(null);
	}

	protected void RadioButtonBrowserLang_CheckedChanged(object sender, EventArgs e)
	{
		SelectUseBrowserLang(selected: true);
	}

	protected void RadioButtonPick_CheckedChanged(object sender, EventArgs e)
	{
		SelectUseBrowserLang(selected: false);
	}

	protected void BtnSave_Click(object sender, EventArgs e)
	{
		Save();
		Redirect();
	}

	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	protected void BtnClearHistory_Click(object sender, EventArgs e)
	{
		UserPreference.ClearUserClickHistory(Preference);
	}

	private static void Redirect()
	{
		SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource | SPRedirectFlags.DoNotEncodeUrl | SPRedirectFlags.RetainUrlHash, HttpContext.Current);
	}

	private void Save()
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Preference, "this.Preference");
		if (CheckBoxQuerySuggest.Checked)
		{
			Preference.EnableSetting(UserPreference.Settings.ShowPrequerySuggestion);
		}
		else
		{
			Preference.DisableSetting(UserPreference.Settings.ShowPrequerySuggestion);
		}
		if (RadioButtonBrowserLang.Checked)
		{
			Preference.QueryLanguages = null;
		}
		else
		{
			List<int> list = new List<int>(DropDownListDefaultLang.Items.Count);
			int result = -1;
			if (int.TryParse(DropDownListDefaultLang.SelectedValue, out result))
			{
				list.Add(result);
			}
			else
			{
				ULS.SendTraceTag(1701590883u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Parsing selected int value from '{0}' failed", DropDownListDefaultLang.SelectedValue);
			}
			foreach (ListItem item in DropDownListDefaultLang.Items)
			{
				if (item != null && !item.Selected)
				{
					if (int.TryParse(item.Value, out result))
					{
						list.Add(result);
						continue;
					}
					ULS.SendTraceTag(1701590884u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Parsing int value from '{0}' failed", item.Value);
				}
			}
			Preference.QueryLanguages = list.ToArray();
		}
		UserPreference.SetUserPreference(Preference);
	}

	private void SelectUseBrowserLang(bool selected)
	{
		if (selected)
		{
			CheckBoxListPick.Enabled = false;
			DropDownListDefaultLang.Enabled = false;
			ValidatorCheckBoxListPick.Enabled = false;
			ValidatorDropDownListDefaultLang.Enabled = false;
		}
		else
		{
			CheckBoxListPick.Enabled = true;
			DropDownListDefaultLang.Enabled = true;
			ValidatorCheckBoxListPick.Enabled = true;
			ValidatorDropDownListDefaultLang.Enabled = true;
		}
	}

	private void PopulateCheckBoxListPick(UserPreference up)
	{
		int[] queryLanguages = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.QueryLanguages;
		for (int i = 0; i < queryLanguages.Length; i++)
		{
			int num = queryLanguages[i];
			string queryLanguageDisplayName = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetQueryLanguageDisplayName(num);
			if (!string.IsNullOrEmpty(queryLanguageDisplayName))
			{
				ListItem listItem = new ListItem();
				listItem.Text = queryLanguageDisplayName;
				listItem.Value = num.ToString(CultureInfo.InvariantCulture);
				if (up != null && up.QueryLanguages != null)
				{
					listItem.Selected = Array.IndexOf(up.QueryLanguages, num) != -1;
				}
				CheckBoxListPick.Items.Add(listItem);
			}
		}
	}

	private void PopulateDropDownListDefaultLang(UserPreference up)
	{
		ListItem selectedItem = DropDownListDefaultLang.SelectedItem;
		DropDownListDefaultLang.Items.Clear();
		int num = 0;
		foreach (ListItem item in CheckBoxListPick.Items)
		{
			if (item == null || !item.Selected)
			{
				continue;
			}
			num++;
			ListItem listItem2 = new ListItem();
			listItem2.Text = SPHttpUtility.HtmlDecode(item.Text);
			listItem2.Value = item.Value;
			if (up != null)
			{
				if (up.QueryLanguages != null && up.QueryLanguages.Length > 0 && string.CompareOrdinal(listItem2.Value, up.QueryLanguages[0].ToString(CultureInfo.InvariantCulture)) == 0)
				{
					listItem2.Selected = true;
				}
			}
			else if (selectedItem != null && string.CompareOrdinal(listItem2.Value, selectedItem.Value) == 0)
			{
				listItem2.Selected = true;
			}
			DropDownListDefaultLang.Items.Add(listItem2);
		}
		switch (num)
		{
		case 5:
			SetUnselectedEnabled(enabled: false);
			break;
		case 4:
			SetUnselectedEnabled(enabled: true);
			break;
		}
		if (DropDownListDefaultLang.Items.Count < 1)
		{
			DropDownListDefaultLang.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditUserPref_SearchLanguagePickDefaultFiller_Text), "-1"));
		}
	}

	private void SetUnselectedEnabled(bool enabled)
	{
		foreach (ListItem item in CheckBoxListPick.Items)
		{
			if (item != null && !item.Selected)
			{
				item.Enabled = enabled;
			}
		}
	}
}
