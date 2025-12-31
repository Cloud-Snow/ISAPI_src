using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public abstract class VariationLabelPage : BasePublishingPage
{
	protected enum PageUIMode
	{
		Add,
		Edit,
		Display
	}

	private const string RedirectPage = "VariationLabels.aspx";

	protected Literal browserWindowTitle;

	protected Literal pageTitle;

	protected Literal pageDescription;

	protected Literal pageError;

	protected Literal creationStatusMessage;

	protected TextBox labelTextBox;

	protected InputFormCustomValidator labelUrlValidator;

	protected TextBox flagControlTextBox;

	protected TextBox descriptionTextBox;

	protected DropDownList languageDropDownList;

	protected DropDownList localeDropDownList;

	protected RadioButtonList hierarchyCreationSitesAndPagesRadioButtonList;

	protected CheckBox sourceVariationSourceHierarchyCheckBox;

	protected Label sourceVariationPublishingTemplateLabel;

	protected DropDownList sourceVariationPublishingTemplateDropDownList;

	protected RequiredFieldValidator variationPublishingTemplateValidator;

	protected Panel sourceVariationWarning;

	protected Button okayButton;

	protected Button cancelButton;

	protected Panel hierarchyCreationPanel;

	private SortedDictionary<string, string> publishingTemplates;

	protected override bool RequireSiteAdministrator => true;

	protected PageUIMode UIMode
	{
		get
		{
			object obj = ViewState["UIMode"];
			if (obj != null)
			{
				return PageUIModeFromString((string)obj);
			}
			return PageUIMode.Add;
		}
		set
		{
			ViewState["UIMode"] = value.ToString();
		}
	}

	private int ListItemId
	{
		get
		{
			object obj = ViewState["ListItemId"];
			if (obj != null)
			{
				string text = (string)obj;
				if (!string.IsNullOrEmpty(text))
				{
					return int.Parse(text, CultureInfo.InvariantCulture);
				}
			}
			return -1;
		}
		set
		{
			ViewState["ListItemId"] = value.ToString(CultureInfo.InvariantCulture);
		}
	}

	private SortedDictionary<string, string> PublishingTemplates
	{
		get
		{
			if (publishingTemplates == null)
			{
				publishingTemplates = new SortedDictionary<string, string>();
				if (!string.IsNullOrEmpty(languageDropDownList.SelectedValue))
				{
					CultureInfo siteTemplateLanguage = new CultureInfo(languageDropDownList.SelectedValue);
					CmsSecurityUtilities.RunWithCollationLCID(siteTemplateLanguage, checked(delegate
					{
						try
						{
							SPSite site = SPContext.Current.Site;
							SPWebTemplateCollection webTemplates = site.GetWebTemplates((uint)siteTemplateLanguage.LCID);
							SPWebTemplateCollection customWebTemplates = site.GetCustomWebTemplates((uint)siteTemplateLanguage.LCID);
							foreach (SPWebTemplate item in webTemplates)
							{
								if (!item.IsHidden && FindFilterCategory(item.FilterCategories))
								{
									publishingTemplates.Add(item.Name, item.Title);
								}
							}
							foreach (SPWebTemplate item2 in customWebTemplates)
							{
								if (!item2.IsHidden && FindFilterCategory(item2.FilterCategories))
								{
									publishingTemplates.Add(item2.Name, item2.Title);
								}
							}
						}
						catch (SPException)
						{
							ULS.SendTraceTag(946304888u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "VariationLabelPage.PublishingTemplates catches SPException, siteTemplateLanguage.LCID: {0}", siteTemplateLanguage.LCID);
						}
					}));
				}
			}
			return publishingTemplates;
		}
	}

	protected SPLocaleCollection Locales => base.Web.RegionalSettings.Locales;

	private static PageUIMode PageUIModeFromString(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return PageUIMode.Add;
		}
		if (string.Compare(value, "add", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return PageUIMode.Add;
		}
		if (string.Compare(value, "edit", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return PageUIMode.Edit;
		}
		if (string.Compare(value, "display", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return PageUIMode.Display;
		}
		return PageUIMode.Add;
	}

	private static bool FindFilterCategory(string filterCategories)
	{
		if (filterCategories == null)
		{
			return false;
		}
		string[] separator = new string[1] { ";#" };
		string[] array = filterCategories.Split(separator, StringSplitOptions.None);
		string[] array2 = array;
		foreach (string strA in array2)
		{
			if (string.Compare(strA, "PublishingSiteTemplate", StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	private static bool IsVariationHierarchyCreated(VariationSettings variationSettings)
	{
		if (variationSettings.SourceLabel != null)
		{
			return !string.IsNullOrEmpty(variationSettings.SourceLabel.TopWebUrl);
		}
		return false;
	}

	protected override void OnInit(EventArgs args)
	{
		base.OnInit(args);
		languageDropDownList.SelectedIndexChanged += languageDropDownListSelectedIndexChanged;
	}

	protected virtual void PopulateVersioned(SPListItem labelItem, VariationLabel sourceLabel)
	{
		ListItem listItem = new ListItem(Resources.GetString("VariationLabelHierarchyCreationModePublishingSitesAndAllPages"), "Publishing Sites and All Pages");
		listItem.Selected = true;
		hierarchyCreationSitesAndPagesRadioButtonList.Items.Add(listItem);
		listItem = new ListItem(Resources.GetString("VariationLabelHierarchyCreationModePublishingSitesOnly"), "Publishing Sites Only");
		hierarchyCreationSitesAndPagesRadioButtonList.Items.Add(listItem);
		listItem = new ListItem(Resources.GetString("VariationLabelHierarchyCreationModeRootSitesOnly"), "Root Sites Only");
		hierarchyCreationSitesAndPagesRadioButtonList.Items.Add(listItem);
		if (sourceLabel != null && string.IsNullOrEmpty(sourceLabel.TopWebUrl))
		{
			hierarchyCreationPanel.Visible = false;
		}
	}

	protected internal virtual void OnOkVersioned(SPListItem labelItem)
	{
		labelItem["Hierarchy Creation Mode"] = hierarchyCreationSitesAndPagesRadioButtonList.SelectedItem.Value;
	}

	protected override void OnLoad(EventArgs args)
	{
		bool flag = false;
		base.OnLoad(args);
		languageDropDownList.EnableViewState = true;
		if (!Page.IsPostBack)
		{
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(SPContext.Current.Site);
			UIMode = PageUIModeFromString(base.Request.QueryString["mode"]);
			SPListItem sPListItem = null;
			string text = base.Request.QueryString["id"];
			if (!string.IsNullOrEmpty(text))
			{
				try
				{
					ListItemId = int.Parse(text, CultureInfo.InvariantCulture);
				}
				catch (FormatException innerException)
				{
					throw new FormatException(Resources.GetString("ErrorListItemIdInvalid"), innerException);
				}
				SPList variationLabelsList = variationSettings.VariationLabelsList;
				try
				{
					sPListItem = variationLabelsList.GetItemById(ListItemId);
				}
				catch (ArgumentException innerException2)
				{
					throw new InvalidOperationException(Resources.GetString("ErrorListItemNotFound"), innerException2);
				}
			}
			if (ListItemId > 0 && UIMode == PageUIMode.Add)
			{
				UIMode = PageUIMode.Display;
			}
			populateLanguages();
			populateLocales();
			if (SourceLabelExists())
			{
				sourceVariationSourceHierarchyCheckBox.Enabled = false;
			}
			if (UIMode == PageUIMode.Display || UIMode == PageUIMode.Edit)
			{
				if (ListItemId <= 0)
				{
					throw new InvalidOperationException(Resources.GetString("ErrorListItemNotFound"));
				}
				if ((bool)sPListItem["Hierarchy Is Created"])
				{
					DisableEditing();
				}
				labelTextBox.Text = (string)sPListItem[SPBuiltInFieldId.Title];
				descriptionTextBox.Text = (string)sPListItem["Description"];
				flagControlTextBox.Text = (string)sPListItem["Flag Control Display Name"];
				ListItem listItem = languageDropDownList.Items.FindByValue((string)sPListItem["Language"]);
				if (listItem != null)
				{
					languageDropDownList.SelectedValue = listItem.Value;
				}
				listItem = localeDropDownList.Items.FindByValue((string)sPListItem["Locale"]);
				if (listItem != null)
				{
					localeDropDownList.SelectedValue = listItem.Value;
				}
				if (SPUtility.ContextCompatibilityLevel < 15)
				{
					listItem = hierarchyCreationSitesAndPagesRadioButtonList.Items.FindByValue((string)sPListItem["Hierarchy Creation Mode"]);
					if (listItem != null)
					{
						hierarchyCreationSitesAndPagesRadioButtonList.SelectedValue = listItem.Value;
					}
				}
				sourceVariationSourceHierarchyCheckBox.Checked = CommonUtilities.GetBoolProperty(sPListItem["Is Source"], defaultVal: false);
				populateTemplates();
				if (sourceVariationSourceHierarchyCheckBox.Checked)
				{
					if (!(bool)sPListItem["Hierarchy Is Created"])
					{
						sourceVariationSourceHierarchyCheckBox.Enabled = true;
					}
					else
					{
						flag = true;
					}
					listItem = sourceVariationPublishingTemplateDropDownList.Items.FindByValue(variationSettings.SourceRootWebTemplate);
					if (listItem != null)
					{
						sourceVariationPublishingTemplateDropDownList.SelectedValue = listItem.Value;
					}
				}
				if (UIMode == PageUIMode.Display)
				{
					descriptionTextBox.Enabled = false;
					DisableEditing();
					okayButton.Visible = false;
					cancelButton.Text = Resources.GetString("VariationLabelAddEditPageCloseButtonLabel");
					if (sPListItem["Hierarchy Is Created"] != null && CommonUtilities.GetBoolProperty(sPListItem["Hierarchy Is Created"], defaultVal: false))
					{
						creationStatusMessage.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditLabelAndDescriptionItemCreatedDescription"));
					}
					else
					{
						creationStatusMessage.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditLabelAndDescriptionItemNotCreatedDescription"));
					}
					browserWindowTitle.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditPageTitleDisplayMode"));
					if (SPUtility.ContextCompatibilityLevel < 15)
					{
						pageTitle.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditPageTitleDisplayMode"));
					}
					pageDescription.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditPageTitleDisplayMode"));
				}
				else if (UIMode == PageUIMode.Edit)
				{
					if (IsVariationHierarchyCreated(variationSettings))
					{
						sourceVariationSourceHierarchyCheckBox.Enabled = false;
						sourceVariationWarning.Visible = false;
					}
					browserWindowTitle.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditPageTitleEditMode"));
					if (SPUtility.ContextCompatibilityLevel < 15)
					{
						pageTitle.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditPageTitleEditMode"));
					}
					pageDescription.Text = SPHttpUtility.NoEncode(Resources.GetString("VariationLabelAddEditPageTitleEditModeLong"));
				}
			}
			else if (UIMode == PageUIMode.Add)
			{
				populateTemplates();
				if (IsVariationHierarchyCreated(variationSettings))
				{
					sourceVariationSourceHierarchyCheckBox.Enabled = false;
				}
			}
			PopulateVersioned(sPListItem, variationSettings.SourceLabel);
			languageDropDownList.Attributes["onchange"] = "if(RepopulateTemplates()=='True'){" + Page.ClientScript.GetPostBackEventReference(languageDropDownList, string.Empty) + " }";
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "{0}\\r\\n\\r\\n{1}", new object[2]
		{
			SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("VariationLabelAddEditSourceVariationSourceHierarchyCheckBoxPrompt0")),
			SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("VariationLabelAddEditSourceVariationSourceHierarchyCheckBoxPrompt1"))
		});
		string postBackEventReference = Page.ClientScript.GetPostBackEventReference(sourceVariationSourceHierarchyCheckBox, string.Empty);
		StringBuilder stringBuilder2 = new StringBuilder();
		stringBuilder2.AppendFormat(CultureInfo.InvariantCulture, "\r\n                        function mso_SourceLabelCheckBoxClicked(checkbox)\r\n                        {{\r\n                            if (checkbox.checked && !confirm('{0}'))\r\n                            {{\r\n                                checkbox.checked = !checkbox.checked;\r\n                            }}\r\n                            else\r\n                            {{\r\n                                {1};\r\n                            }}\r\n                        }}", new object[2]
		{
			stringBuilder.ToString(),
			postBackEventReference
		});
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(VariationLabelPage), "mso_SourceLabelCheckBoxScript", stringBuilder2.ToString());
		sourceVariationSourceHierarchyCheckBox.Attributes["onclick"] = "mso_SourceLabelCheckBoxClicked(this);";
		bool visible = sourceVariationPublishingTemplateDropDownList.Items.Count > 0;
		sourceVariationPublishingTemplateDropDownList.Visible = visible;
		bool flag2 = false;
		if (base.Site.CompatibilityLevel >= 15)
		{
			flag2 = true;
			sourceVariationSourceHierarchyCheckBox.Visible = false;
			sourceVariationSourceHierarchyCheckBox.Enabled = false;
			sourceVariationSourceHierarchyCheckBox.Checked = true;
		}
		else
		{
			flag2 = sourceVariationSourceHierarchyCheckBox.Enabled && sourceVariationSourceHierarchyCheckBox.Checked;
			sourceVariationPublishingTemplateLabel.Visible = visible;
			sourceVariationPublishingTemplateLabel.Enabled = flag2;
			sourceVariationWarning.Visible = visible;
		}
		sourceVariationPublishingTemplateDropDownList.Enabled = flag2;
		variationPublishingTemplateValidator.Enabled = sourceVariationPublishingTemplateDropDownList.Enabled;
		if (flag)
		{
			sourceVariationPublishingTemplateDropDownList.Enabled = false;
			if (SPUtility.ContextCompatibilityLevel < 15)
			{
				sourceVariationPublishingTemplateLabel.Enabled = false;
			}
		}
	}

	protected virtual void DisableEditing()
	{
		labelTextBox.Enabled = false;
		languageDropDownList.Enabled = false;
		localeDropDownList.Enabled = false;
		hierarchyCreationSitesAndPagesRadioButtonList.Enabled = false;
		sourceVariationSourceHierarchyCheckBox.Enabled = false;
		sourceVariationPublishingTemplateLabel.Enabled = false;
		sourceVariationWarning.Visible = false;
	}

	protected void OkayButtonClick(object sender, EventArgs args)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		if (!base.IsValid)
		{
			return;
		}
		using (VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(SPContext.Current.Site))
		{
			SPList variationLabelsList = variationSettings.VariationLabelsList;
			if (!DuplicateLabelCheck(variationSettings) || (UIMode == PageUIMode.Add && !createNewRootArea(SPContext.Current.Site)))
			{
				return;
			}
			SPListItem sPListItem;
			try
			{
				if (UIMode == PageUIMode.Add)
				{
					sPListItem = variationLabelsList.AddItem();
					sPListItem["Hierarchy Is Created"] = false;
				}
				else
				{
					sPListItem = variationLabelsList.GetItemById(ListItemId);
					if (!(bool)sPListItem["Hierarchy Is Created"] && !createNewRootArea(SPContext.Current.Site))
					{
						return;
					}
				}
			}
			catch (ArgumentException innerException)
			{
				throw new InvalidOperationException(Resources.GetString("ErrorListItemNotFound"), innerException);
			}
			sPListItem[SPBuiltInFieldId.Title] = labelTextBox.Text;
			sPListItem["Description"] = descriptionTextBox.Text;
			sPListItem["Flag Control Display Name"] = flagControlTextBox.Text;
			sPListItem["Language"] = languageDropDownList.SelectedItem.Value;
			sPListItem["Locale"] = localeDropDownList.SelectedItem.Value;
			sPListItem["Is Source"] = sourceVariationSourceHierarchyCheckBox.Checked;
			OnOkVersioned(sPListItem);
			if (sourceVariationSourceHierarchyCheckBox.Checked)
			{
				variationSettings.SourceRootWebTemplate = sourceVariationPublishingTemplateDropDownList.SelectedItem.Value;
				variationSettings.Update();
			}
			sPListItem.Update();
		}
		if (UIMode == PageUIMode.Edit || UIMode == PageUIMode.Display)
		{
			SPUtility.Redirect("VariationLabels.aspx", SPRedirectFlags.RelativeToLayoutsPage, Context);
			return;
		}
		if (SPUtility.ContextCompatibilityLevel >= 15)
		{
			VariationLabelsPage.EnqueueCreateHierarchiesWorkItemAndRedirectToSubmitVariationsPage(this, pageError);
			return;
		}
		if (FinishUrl == null)
		{
			FinishUrl = SPUtility.GetWebLayoutsFolder(base.CurrentPublishingWeb.Web) + "VariationLabels.aspx";
		}
		RedirectToFinishUrl();
	}

	protected void CancelButtonClick(object sender, EventArgs args)
	{
		SPUtility.Redirect("VariationLabels.aspx", SPRedirectFlags.RelativeToLayoutsPage, Context);
	}

	private bool DuplicateLabelCheck(VariationSettings variationSettings)
	{
		SPListItem variationLabelItem = VariationLabel.GetVariationLabelItem(variationSettings, labelTextBox.Text);
		if (variationLabelItem != null && variationLabelItem.ID != ListItemId)
		{
			pageError.Text = SPHttpUtility.NoEncode(Resources.GetString("VariantLabelAddDuplicateError"));
			return false;
		}
		return true;
	}

	private void languageDropDownListSelectedIndexChanged(object sender, EventArgs e)
	{
		if (sourceVariationSourceHierarchyCheckBox.Checked)
		{
			populateTemplates();
		}
	}

	internal static IEnumerable GetAncestors(CultureInfo culture)
	{
		for (CultureInfo currentCulture = culture; currentCulture != CultureInfo.InvariantCulture; currentCulture = currentCulture.Parent)
		{
			yield return currentCulture;
		}
	}

	internal static IEnumerator<CultureInfo> Languages(SPLanguageCollection langs)
	{
		List<CultureInfo> list = new List<CultureInfo>(langs.Count);
		foreach (SPLanguage lang in langs)
		{
			list.Add(new CultureInfo(lang.LCID));
		}
		return list.GetEnumerator();
	}

	internal static IEnumerable EnumerateLanguages(IEnumerator<CultureInfo> languages)
	{
		CommonUtilities.ConfirmNotNull(languages, "languages");
		while (languages.MoveNext())
		{
			yield return languages.Current;
		}
	}

	internal static List<KeyValuePair<int, string>> GetListOfInstalledSiteLanguages(IEnumerator<CultureInfo> enumeratedCultures, SPLanguageCollection availableLanguages)
	{
		List<KeyValuePair<int, string>> list = new List<KeyValuePair<int, string>>();
		foreach (CultureInfo item in EnumerateLanguages(enumeratedCultures))
		{
			int lCID = item.LCID;
			bool flag = false;
			foreach (SPLanguage availableLanguage in availableLanguages)
			{
				foreach (CultureInfo ancestor in GetAncestors(CultureInfo.GetCultureInfo(availableLanguage.LCID)))
				{
					if (ancestor.LCID == lCID)
					{
						flag = true;
						list.Add(new KeyValuePair<int, string>(ancestor.LCID, availableLanguage.DisplayName));
						break;
					}
				}
				if (flag)
				{
					break;
				}
			}
			if (!flag)
			{
				list.Add(new KeyValuePair<int, string>(lCID, item.DisplayName));
			}
		}
		return list;
	}

	private void populateLanguages()
	{
		List<KeyValuePair<int, string>> list = new List<KeyValuePair<int, string>>();
		SPLanguageCollection globalLanguages = SPLanguageSettings.GetGlobalLanguages(SPContext.Current.Site.CompatibilityLevel);
		list = GetListOfInstalledSiteLanguages(Languages(base.Web.RegionalSettings.InstalledLanguages), globalLanguages);
		checked
		{
			if (list.Count == 1)
			{
				CultureInfo cultureInfo = new CultureInfo(list[0].Key);
				languageDropDownList.Items.Add(new ListItem(list[0].Value.ToString(CultureInfo.InvariantCulture), cultureInfo.Name));
			}
			else if (list.Count > 1)
			{
				languageDropDownList.Items.Add(new ListItem(Resources.GetString("VariantLabelPleaseSelect"), string.Empty));
				SortedList sortedList = new SortedList(new Comparer(new CultureInfo(Convert.ToInt32(CommonUtilities.GetCurrentUserOrWebCollationLCID(SPContext.Current.Web)))));
				for (int i = 0; i < list.Count; i++)
				{
					CultureInfo cultureInfo2 = new CultureInfo(list[i].Key);
					ListItem value = new ListItem(list[i].Value.ToString(CultureInfo.InvariantCulture), cultureInfo2.Name);
					sortedList.Add(list[i].Value.ToString(CultureInfo.InvariantCulture), value);
				}
				for (int j = 0; j < sortedList.Count; j++)
				{
					languageDropDownList.Items.Add((ListItem)sortedList.GetByIndex(j));
				}
			}
		}
	}

	private void populateLocales()
	{
		localeDropDownList.Items.Add(new ListItem(Resources.GetString("VariantLabelPleaseSelect"), string.Empty));
		SortedList sortedList = new SortedList(new Comparer(new CultureInfo(Convert.ToInt32(CommonUtilities.GetCurrentUserOrWebCollationLCID(SPContext.Current.Web)))));
		foreach (SPLocale locale in Locales)
		{
			ListItem value = new ListItem(locale.DisplayName, locale.LCID.ToString(CultureInfo.InvariantCulture));
			sortedList.Add(locale.DisplayName, value);
		}
		for (int i = 0; i < sortedList.Count; i = checked(i + 1))
		{
			localeDropDownList.Items.Add((ListItem)sortedList.GetByIndex(i));
		}
	}

	private void populateTemplates()
	{
		sourceVariationPublishingTemplateDropDownList.Items.Clear();
		int num = 0;
		int selectedIndex = 0;
		foreach (KeyValuePair<string, string> publishingTemplate in PublishingTemplates)
		{
			if (string.Equals(publishingTemplate.Key, "BLANKINTERNET#2", StringComparison.Ordinal))
			{
				selectedIndex = num;
			}
			sourceVariationPublishingTemplateDropDownList.Items.Add(new ListItem(publishingTemplate.Value, publishingTemplate.Key));
			num = checked(num + 1);
		}
		if (PublishingTemplates.Count > 0)
		{
			sourceVariationPublishingTemplateDropDownList.Visible = true;
			if (UIMode == PageUIMode.Add)
			{
				sourceVariationPublishingTemplateDropDownList.SelectedIndex = selectedIndex;
			}
		}
	}

	private static bool SourceLabelExists()
	{
		using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(SPContext.Current.Site);
		SPList variationLabelsList = variationSettings.VariationLabelsList;
		SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "Is_x0020_Source", SPFieldType.Boolean, Store.GetWssBooleanFieldValueFromBoolean(boolValue: true).ToString());
		camlQuery.RowLimit = 1u;
		SPListItemCollection items = variationLabelsList.GetItems(camlQuery);
		if (items.Count > 0)
		{
			return true;
		}
		return false;
	}

	protected void ValidateLabelUrl(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			return;
		}
		e.IsValid = true;
		string labelWebUrl = labelTextBox.Text;
		if (!labelTextBox.Enabled || string.IsNullOrEmpty(labelWebUrl))
		{
			return;
		}
		Guid siteID = base.Site.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteID);
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite);
			string rootPublishingWebUrl = cachedVariationSettings.RootPublishingWebUrl;
			if (!string.IsNullOrEmpty(rootPublishingWebUrl))
			{
				labelWebUrl = CommonUtilities.ConcatUrls(rootPublishingWebUrl, labelWebUrl);
				using SPWeb sPWeb = sPSite.OpenWeb(CommonUtilities.GetSiteRelativeUrlFromFullUrl(labelWebUrl));
				if (sPWeb.Exists)
				{
					e.IsValid = false;
					labelUrlValidator.ErrorMessage = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("NewVariationSiteErrorTargetWebAlreadyExist", labelWebUrl));
				}
				return;
			}
			if (SPUtility.ContextCompatibilityLevel < 15)
			{
				e.IsValid = false;
				labelUrlValidator.ErrorMessage = SPHttpUtility.HtmlEncode(Resources.GetString("VariationLabelsCreateHierarchiesErrorNoRootVarWeb"));
			}
		});
	}

	protected virtual bool createNewRootArea(SPSite currentSite)
	{
		return true;
	}
}
