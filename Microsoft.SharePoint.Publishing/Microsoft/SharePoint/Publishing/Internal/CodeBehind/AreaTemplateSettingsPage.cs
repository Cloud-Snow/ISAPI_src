using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class AreaTemplateSettingsPage : BasePublishingPage
{
	protected DropDownListWithDetails pageLayoutPreviewer;

	protected DropDownListWithDetails siteTemplateDropDownListWithDetails;

	private ArrayList siteTemplateDataList;

	protected GroupedItemPicker pageLayoutPicker;

	protected RadioButton pageLayoutsAllRadioButton;

	protected RadioButton pageLayoutsCustomRadioButton;

	protected RadioButton pageLayoutsInheritRadioButton;

	protected CheckBox pageLayoutsResetCheckbox;

	protected DelegateValidationControl pageLayoutsValidation;

	protected GroupedItemPicker siteTemplatePicker;

	protected RadioButton siteTemplatesAllRadioButton;

	protected RadioButton siteTemplatesCustomRadioButton;

	protected RadioButton siteTemplatesInheritRadioButton;

	protected CheckBox siteTemplatesResetCheckbox;

	protected DelegateValidationControl siteTemplatesValidation;

	protected HtmlSelect pageLayoutSelectCandidate;

	protected HtmlSelect pageLayoutSelectResult;

	protected HtmlSelect siteTemplateSelectCandidate;

	protected HtmlSelect siteTemplateSelectResult;

	protected InputFormSection pageLayoutSection;

	private bool siteContainsPageLayouts = true;

	protected HtmlGenericControl defaultLayoutPreview;

	protected RadioButton defaultPageLayoutInheritRadioButton;

	protected RadioButton defaultPageLayoutSelectRadioButton;

	protected DropDownListWithDetails defaultPageLayoutPicker;

	protected CheckBox newPageSettingsResetCheckbox;

	protected CheckBox avoidSpacesInNewPageNameCheckBox;

	protected Button buttonCancel;

	private string languageNeutralDisplayName = "";

	public static readonly SPBasePermissions RequiredRightsMask = SPBasePermissions.ManageSubwebs | SPBasePermissions.ManageWeb;

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			languageNeutralDisplayName = Resources.GetString("GroupItemPickerGroupAll");
			InitializeSiteTemplatesSection();
			InitializePageLayoutsSection();
			InitializeDefaultPageLayoutSection();
			InitializeAllowSpacesInNewPageNameSection();
		}
		else
		{
			pageLayoutsValidation.ValidationCallback = PageLayoutsValidationCallback;
			siteTemplatesValidation.ValidationCallback = SiteTemplatesValidationCallback;
		}
		ConfigureCancelButton(buttonCancel);
	}

	protected void ButtonOkUpdatePageClick(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			ULS.SendTraceTag(913273465u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AreaTemplateSettings.aspx: Page.IsValid is false");
			return;
		}
		SPLongOperation.Begin(delegate(SPLongOperation operation)
		{
			SaveSiteTemplateSettings();
			SavePageLayoutSettings();
			SaveDefaultPageLayout();
			SaveAllowSpacesInNewPageName();
			base.CurrentPublishingWeb.Update();
			if (pageLayoutsResetCheckbox.Checked)
			{
				base.CurrentPublishingWeb.PushdownInheritanceOfAvailablePageLayouts(useSynchronous: true, string.Empty, string.Empty, PublishingWeb.FinishPushdown, throwExceptionOnFailure: true);
			}
			if (newPageSettingsResetCheckbox.Checked)
			{
				base.CurrentPublishingWeb.PushdownInheritanceOfDefaultPageLayout(useSynchronous: true, string.Empty, string.Empty, PublishingWeb.FinishPushdown, throwExceptionOnFailure: true);
			}
			if (base.RequestComesFromADialog)
			{
				operation.EndScript("window.frameElement.commitPopup({0});");
			}
			else
			{
				operation.End(FinishUrl ?? AlternateUrl ?? "settings.aspx");
			}
		});
	}

	private void AddSelectedPageLayout(PageLayout pageLayout)
	{
		pageLayoutPicker.AddInitialSelection(pageLayout.ListItem.Url, pageLayout.UIDisplayName);
	}

	private string GetWebTemplateDisplayValue(SPWebTemplate webTemplate, bool isForAllLanguages)
	{
		string empty = string.Empty;
		return string.Concat(str2: (!isForAllLanguages) ? new CultureInfo(checked((int)webTemplate.Lcid)).Name : languageNeutralDisplayName, str0: webTemplate.Title, str1: " (", str3: ")");
	}

	private void AddWebTemplateToSiteTemplatePicker(SPWebTemplate webTemplate, SPLanguage language)
	{
		if (!webTemplate.IsHidden && !webTemplate.IsRootWebOnly)
		{
			bool isForAllLanguages = false;
			string empty = string.Empty;
			string empty2 = string.Empty;
			if (language == null)
			{
				empty = "*";
				empty2 = "(" + languageNeutralDisplayName + ")";
				isForAllLanguages = true;
			}
			else
			{
				empty = language.LCID.ToString(CultureInfo.InvariantCulture);
				empty2 = language.DisplayName;
			}
			siteTemplatePicker.AddChoice(empty + "-" + webTemplate.Name, GetWebTemplateDisplayValue(webTemplate, isForAllLanguages), siteTemplateDataList.Count.ToString(CultureInfo.InstalledUICulture), empty2);
			DropDownListWithDetails.ItemInfo itemInfo = new DropDownListWithDetails.ItemInfo
			{
				DescriptionHtml = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(webTemplate.Description),
				Name = webTemplate.Name,
				PreviewImageUrl = webTemplate.ImageUrl
			};
			siteTemplateDataList.Add(itemInfo);
		}
	}

	private SPWebTemplate[] GetAllAvailableLanguageNeutralWebTemplates()
	{
		ArrayList arrayList = new ArrayList();
		Hashtable webTemplateUniqueIdHash = new Hashtable();
		int lCID = CultureInfo.CurrentUICulture.LCID;
		checked
		{
			GetAvailableWebTemplates((uint)lCID, base.CurrentPublishingWeb.Web.Site, webTemplateUniqueIdHash, arrayList);
			SPLanguageCollection installedLanguages = base.CurrentPublishingWeb.Web.RegionalSettings.InstalledLanguages;
			foreach (SPLanguage item in installedLanguages)
			{
				if (item.LCID != lCID)
				{
					GetAvailableWebTemplates((uint)item.LCID, base.CurrentPublishingWeb.Web.Site, webTemplateUniqueIdHash, arrayList);
				}
			}
			return (SPWebTemplate[])arrayList.ToArray(typeof(SPWebTemplate));
		}
	}

	private static void GetAvailableWebTemplates(uint lcid, SPSite site, Hashtable webTemplateUniqueIdHash, ArrayList webTemplatesArray)
	{
		SPWebTemplateCollection webTemplates = site.GetWebTemplates(lcid);
		foreach (SPWebTemplate item in webTemplates)
		{
			if (!webTemplateUniqueIdHash.ContainsKey(item.Name))
			{
				webTemplateUniqueIdHash.Add(item.Name, item.Name);
				webTemplatesArray.Add(item);
			}
		}
		SPWebTemplateCollection customWebTemplates = site.GetCustomWebTemplates(lcid);
		foreach (SPWebTemplate item2 in customWebTemplates)
		{
			if (!webTemplateUniqueIdHash.ContainsKey(item2.Name))
			{
				webTemplateUniqueIdHash.Add(item2.Name, item2.Name);
				webTemplatesArray.Add(item2);
			}
		}
	}

	private string GetSelectedSiteTemplatesAsString()
	{
		ICollection selectedIds = siteTemplatePicker.SelectedIds;
		StringBuilder stringBuilder = new StringBuilder();
		if (selectedIds.Count > 0)
		{
			foreach (string item in selectedIds)
			{
				stringBuilder.Append(item + ";");
			}
		}
		return stringBuilder.ToString();
	}

	private PageLayout[] GetSelectedPageLayouts()
	{
		ICollection selectedIds = pageLayoutPicker.SelectedIds;
		ArrayList arrayList = new ArrayList();
		if (selectedIds.Count > 0)
		{
			foreach (string item in selectedIds)
			{
				SPFile fileFromUrl = CommonUtilities.GetFileFromUrl(item, base.CurrentPublishingWeb.Web.Site);
				if (fileFromUrl != null && fileFromUrl.Exists && fileFromUrl.Item != null)
				{
					arrayList.Add(new PageLayout(fileFromUrl.Item));
				}
			}
		}
		return (PageLayout[])arrayList.ToArray(typeof(PageLayout));
	}

	private void InitializePageLayoutPicker()
	{
		PublishingSite publishingSite = new PublishingSite(base.CurrentPublishingWeb.Web.Site);
		PageLayoutCollection pageLayouts = publishingSite.PageLayouts;
		if (pageLayouts.Count == 0)
		{
			siteContainsPageLayouts = false;
		}
		int num = 0;
		DropDownListWithDetails.ItemInfo[] array = new DropDownListWithDetails.ItemInfo[pageLayouts.Count];
		foreach (PageLayout item in pageLayouts)
		{
			pageLayoutPicker.AddChoice(item.ListItem.Url, item.UIDisplayName, num.ToString(CultureInfo.CurrentCulture), Resources.GetString("GroupItemPickerGroupAll") + " ");
			ref DropDownListWithDetails.ItemInfo reference = ref array[num];
			reference = new DropDownListWithDetails.ItemInfo(item, base.Site);
			num = checked(num + 1);
		}
		HtmlSelect htmlSelect = pageLayoutSelectCandidate;
		int size = (pageLayoutSelectResult.Size = 10);
		htmlSelect.Size = size;
		pageLayoutPreviewer.DataList = array;
		if (!base.CurrentPublishingWeb.IsAllowingAllPageLayouts || base.CurrentPublishingWeb.IsInheritingAvailablePageLayouts)
		{
			PageLayout[] availablePageLayouts = base.CurrentPublishingWeb.GetAvailablePageLayouts();
			PageLayout[] array2 = availablePageLayouts;
			foreach (PageLayout pageLayout in array2)
			{
				AddSelectedPageLayout(pageLayout);
			}
		}
	}

	private void InitializePageLayoutsSection()
	{
		pageLayoutsInheritRadioButton.Enabled = !base.CurrentPublishingWeb.IsRoot;
		if (base.CurrentPublishingWeb.IsInheritingAvailablePageLayouts)
		{
			pageLayoutsInheritRadioButton.Checked = true;
		}
		else if (base.CurrentPublishingWeb.IsAllowingAllPageLayouts)
		{
			pageLayoutsAllRadioButton.Checked = true;
		}
		else
		{
			pageLayoutsCustomRadioButton.Checked = true;
		}
		InitializePageLayoutPicker();
		if (!siteContainsPageLayouts)
		{
			pageLayoutSection.Visible = false;
		}
	}

	private void InitializeSiteTemplatesSection()
	{
		siteTemplatesInheritRadioButton.Enabled = !base.CurrentPublishingWeb.IsRoot;
		if (base.CurrentPublishingWeb.IsInheritingAvailableWebTemplates)
		{
			siteTemplatesInheritRadioButton.Checked = true;
		}
		else if (base.CurrentPublishingWeb.IsAllowingAllWebTemplates)
		{
			siteTemplatesAllRadioButton.Checked = true;
		}
		else
		{
			siteTemplatesCustomRadioButton.Checked = true;
		}
		InitializeSiteTemplatePicker();
	}

	private void InitializeSiteTemplatePicker()
	{
		SPSite site = base.CurrentPublishingWeb.Web.Site;
		siteTemplateDataList = new ArrayList();
		SPLanguageCollection installedLanguages = base.CurrentPublishingWeb.Web.RegionalSettings.InstalledLanguages;
		checked
		{
			foreach (SPLanguage item in installedLanguages)
			{
				SPWebTemplateCollection webTemplates = site.GetWebTemplates((uint)item.LCID);
				foreach (SPWebTemplate item2 in webTemplates)
				{
					AddWebTemplateToSiteTemplatePicker(item2, item);
				}
				SPWebTemplateCollection customWebTemplates = base.CurrentPublishingWeb.Web.Site.GetCustomWebTemplates((uint)item.LCID);
				foreach (SPWebTemplate item3 in customWebTemplates)
				{
					AddWebTemplateToSiteTemplatePicker(item3, item);
				}
				if (base.CurrentPublishingWeb.IsAllowingAllWebTemplates && !base.CurrentPublishingWeb.IsInheritingAvailableWebTemplates)
				{
					continue;
				}
				SPWebTemplateCollection availableWebTemplates = base.CurrentPublishingWeb.Web.GetAvailableWebTemplates((uint)item.LCID, doIncludeCrossLanguage: false);
				foreach (SPWebTemplate item4 in availableWebTemplates)
				{
					if (!item4.IsHidden && !item4.IsRootWebOnly)
					{
						siteTemplatePicker.AddInitialSelection(item.LCID.ToString(CultureInfo.InvariantCulture) + "-" + item4.Name, GetWebTemplateDisplayValue(item4, isForAllLanguages: false));
					}
				}
			}
			SPWebTemplate[] allAvailableLanguageNeutralWebTemplates = GetAllAvailableLanguageNeutralWebTemplates();
			bool isForAllLanguages = true;
			SPWebTemplate[] array = allAvailableLanguageNeutralWebTemplates;
			foreach (SPWebTemplate webTemplate3 in array)
			{
				AddWebTemplateToSiteTemplatePicker(webTemplate3, null);
			}
			if (!base.CurrentPublishingWeb.IsAllowingAllWebTemplates || base.CurrentPublishingWeb.IsInheritingAvailableWebTemplates)
			{
				SPWebTemplateCollection availableCrossLanguageWebTemplates = base.CurrentPublishingWeb.Web.GetAvailableCrossLanguageWebTemplates();
				foreach (SPWebTemplate item5 in availableCrossLanguageWebTemplates)
				{
					if (!item5.IsHidden && !item5.IsRootWebOnly)
					{
						siteTemplatePicker.AddInitialSelection("*-" + item5.Name, GetWebTemplateDisplayValue(item5, isForAllLanguages));
					}
				}
			}
			HtmlSelect htmlSelect = siteTemplateSelectCandidate;
			int size = (siteTemplateSelectResult.Size = 10);
			htmlSelect.Size = size;
			siteTemplateDropDownListWithDetails.DataList = (DropDownListWithDetails.ItemInfo[])siteTemplateDataList.ToArray(typeof(DropDownListWithDetails.ItemInfo));
		}
	}

	private void PageLayoutsValidationCallback(DelegateValidationControl validationControl)
	{
		bool flag = true;
		string errorMessage = "";
		if (pageLayoutsCustomRadioButton.Checked && pageLayoutPicker.SelectedIds.Count <= 0)
		{
			flag = false;
			errorMessage = Resources.GetString("AreaTemplateSettingsPageLayoutsEmpty");
		}
		validationControl.IsValid = flag;
		if (!flag)
		{
			validationControl.ErrorMessage = errorMessage;
		}
	}

	private void SavePageLayoutSettings()
	{
		PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
		if (pageLayoutsInheritRadioButton.Checked)
		{
			currentPublishingWeb.InheritAvailablePageLayouts();
			return;
		}
		if (pageLayoutsAllRadioButton.Checked)
		{
			currentPublishingWeb.AllowAllPageLayouts(resetAllSubsitesToInherit: false);
			return;
		}
		PageLayout[] selectedPageLayouts = GetSelectedPageLayouts();
		currentPublishingWeb.SetAvailablePageLayouts(selectedPageLayouts, resetAllSubsitesToInherit: false);
		PageLayout[] array = selectedPageLayouts;
		foreach (PageLayout pageLayout in array)
		{
			pageLayout.ListItem.Web.Close();
		}
	}

	private void SaveSiteTemplateSettings()
	{
		PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
		if (siteTemplatesInheritRadioButton.Checked)
		{
			currentPublishingWeb.InheritAvailableWebTemplates(useSynchronous: true, string.Empty, string.Empty, PublishingWeb.FinishPushdown, throwExceptionOnFailure: true);
		}
		else if (siteTemplatesAllRadioButton.Checked)
		{
			currentPublishingWeb.SetAndPushdownAvailableWebTemplates(string.Empty, siteTemplatesResetCheckbox.Checked, useSynchronous: true, string.Empty, string.Empty, PublishingWeb.FinishPushdown, throwExceptionOnFailure: true);
		}
		else
		{
			currentPublishingWeb.SetAndPushdownAvailableWebTemplates(GetSelectedSiteTemplatesAsString(), siteTemplatesResetCheckbox.Checked, useSynchronous: true, string.Empty, string.Empty, PublishingWeb.FinishPushdown, throwExceptionOnFailure: true);
		}
	}

	private void SiteTemplatesValidationCallback(DelegateValidationControl validationControl)
	{
		bool flag = true;
		string errorMessage = "";
		if (siteTemplatesCustomRadioButton.Checked && siteTemplatePicker.SelectedIds.Count <= 0)
		{
			flag = false;
			errorMessage = Resources.GetString("AreaTemplateSettingsSiteTemplatesEmpty");
		}
		validationControl.IsValid = flag;
		if (!flag)
		{
			validationControl.ErrorMessage = errorMessage;
		}
	}

	private void InitializeDefaultPageLayoutSection()
	{
		defaultPageLayoutInheritRadioButton.Enabled = !base.CurrentPublishingWeb.IsRoot;
		if (base.CurrentPublishingWeb.IsInheritingDefaultPageLayout)
		{
			defaultPageLayoutInheritRadioButton.Checked = true;
			defaultLayoutPreview.Style.Add("display", "none");
		}
		else
		{
			defaultPageLayoutSelectRadioButton.Checked = true;
		}
		PageLayout[] availablePageLayouts = base.CurrentPublishingWeb.GetAvailablePageLayouts();
		defaultPageLayoutPicker.DataList = DropDownListWithDetails.ItemInfo.PopulateDataList(availablePageLayouts, base.Site);
		PageLayout defaultPageLayout = base.CurrentPublishingWeb.DefaultPageLayout;
		if (defaultPageLayout != null)
		{
			defaultPageLayoutPicker.SetSelectionByValue(defaultPageLayout.ListItem.ID.ToString(CultureInfo.InvariantCulture));
		}
	}

	private void InitializeAllowSpacesInNewPageNameSection()
	{
		avoidSpacesInNewPageNameCheckBox.Checked = !base.CurrentPublishingWeb.GetBooleanProperty("__AllowSpacesInNewPageName", defaultValue: false);
	}

	private void SaveDefaultPageLayout()
	{
		if (defaultPageLayoutInheritRadioButton.Checked)
		{
			base.CurrentPublishingWeb.InheritDefaultPageLayout();
			return;
		}
		int result = -1;
		if (int.TryParse(defaultPageLayoutPicker.SelectedValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
		{
			SPList catalog = base.CurrentPublishingWeb.Web.Site.GetCatalog(SPListTemplateType.MasterPageCatalog);
			SPListItem itemById = catalog.GetItemById(result);
			if (itemById != null)
			{
				base.CurrentPublishingWeb.SetDefaultPageLayout(new PageLayout(itemById), resetAllSubsitesToInherit: false);
			}
		}
	}

	private void SaveAllowSpacesInNewPageName()
	{
		if (avoidSpacesInNewPageNameCheckBox.Checked == base.CurrentPublishingWeb.GetBooleanProperty("__AllowSpacesInNewPageName", defaultValue: false))
		{
			base.CurrentPublishingWeb.SetBooleanProperty("__AllowSpacesInNewPageName", !avoidSpacesInNewPageNameCheckBox.Checked);
		}
	}
}
