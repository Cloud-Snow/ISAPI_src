using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query.Gateway;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Publishing.Design;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CatalogSourcePage : BasePublishingPage
{
	private enum PageUIMode
	{
		Add,
		Edit,
		Display
	}

	private const string IDParam = "id";

	private const string NameParam = "name";

	protected System.Web.UI.WebControls.Label catalogNameLabel;

	protected InputFormSection aboutMissingSections;

	protected System.Web.UI.WebControls.Label missingSectionDescription;

	protected InputFormSection connectionTypeSection;

	protected InputFormRadioButton fullConnection;

	protected InputFormRadioButton manualConnection;

	protected InputFormSection parentNavTermSection;

	protected InputFormRadioButton rootLocationRadioButton;

	protected InputFormRadioButton termLocationRadioButton;

	protected TaxonomyWebTaggingControl parentNavTermControl;

	protected DelegateValidationControl parentNavTermValidator;

	protected InputFormSection selectTaggingTermSetSection;

	protected DropDownList taggingFieldDropdown;

	protected EncodedLiteral tagPickerLabel;

	protected TaxonomyWebTaggingControl taggingTaxonomyItemPicker;

	protected TaxonomyItemPicker taggingTaxonomyItemPickerGlobal;

	protected HtmlGenericControl taggingFieldValidation;

	protected HtmlGenericControl taggingTermValidation;

	protected CheckBox includeParentCheckbox;

	protected InputFormSection pinningHierarchySection;

	protected CheckBox pinTermSetCheckbox;

	protected InputFormRadioButton noURLRewriteRadioButton;

	protected InputFormRadioButton urlRewriteRadioButton;

	protected RadioButtonWithChild useDefaultURLRewriteRadio;

	protected System.Web.UI.WebControls.Label rewriteRulePrefix;

	protected System.Web.UI.WebControls.Label rewriteRulePrefix2;

	protected System.Web.UI.WebControls.Label rewriteRulePrefix3;

	protected System.Web.UI.WebControls.Label staticRewritingRuleLabel;

	protected RadioButtonWithChild pickURLRewriteRadio;

	protected System.Web.UI.WebControls.Label rewritingRuleLabel;

	protected SPHtmlSelect pkselectCandidate;

	protected SPHtmlSelect pkselectResult;

	protected GroupedItemPicker fieldPicker;

	protected Button moveUpButton;

	protected Button moveDownButton;

	protected HtmlGenericControl defaultPropertiesValidation;

	protected RadioButtonWithChild editURLManuallyCheckbox;

	protected InputFormTextBox editURLManuallyInput;

	protected InputFormSection rollupUrlSection;

	protected RadioButtonWithChild autocreateLandingPage;

	protected RadioButtonWithChild pickLandingPage;

	protected AssetUrlSelector rollupPageSelector;

	protected DropDownListWithDetails rollupMasterPageSelectionControl;

	protected DelegateValidationControl landingPageValidation;

	protected InputFormSection viewerPageSection;

	protected RadioButtonWithChild autocreateViewerPage;

	protected RadioButtonWithChild pickViewerPage;

	protected AssetUrlSelector viewerPageSelector;

	protected DropDownListWithDetails viewerMasterPageSelectionControl;

	protected DelegateValidationControl viewerPageValidation;

	protected Button btnSave;

	protected Button cancelButton;

	protected SPPageStatusSetter pageStatus;

	private CatalogConnectionManager catalogConfig;

	private TaxonomySession taxSession;

	private Dictionary<string, Refinement> managedProperties;

	private SPListItem editableViewerMasterPageItem;

	private SPListItem editableRollupMasterPageItem;

	private bool managedNavEnabled;

	private string errorPageMsg;

	protected string sourceUrl;

	private PublishingPage categoryPage;

	private PublishingPage viewerPage;

	protected CustomValidator masterValidation1;

	protected CustomValidator masterValidation2;

	private List<Control> SectionsNotAvailableToEdit
	{
		get
		{
			List<Control> list = new List<Control>();
			list.Add(connectionTypeSection);
			list.Add(parentNavTermSection);
			list.Add(taggingTaxonomyItemPicker);
			list.Add(tagPickerLabel);
			list.Add(includeParentCheckbox);
			list.Add(taggingTaxonomyItemPickerGlobal);
			list.Add(pinningHierarchySection);
			list.Add(rollupUrlSection);
			list.Add(viewerPageSection);
			return list;
		}
	}

	private List<Control> ControlsNotAvailableForBasic
	{
		get
		{
			List<Control> list = new List<Control>();
			list.Add(rootLocationRadioButton);
			list.Add(termLocationRadioButton);
			list.Add(parentNavTermControl);
			list.Add(taggingFieldDropdown);
			list.Add(taggingTaxonomyItemPicker);
			list.Add(includeParentCheckbox);
			list.Add(pinTermSetCheckbox);
			list.Add(noURLRewriteRadioButton);
			list.Add(urlRewriteRadioButton);
			list.Add(useDefaultURLRewriteRadio);
			list.Add(pickURLRewriteRadio);
			list.Add(editURLManuallyCheckbox);
			list.Add(editURLManuallyInput);
			list.Add(autocreateLandingPage);
			list.Add(pickLandingPage);
			list.Add(autocreateViewerPage);
			list.Add(pickViewerPage);
			list.Add(rollupMasterPageSelectionControl);
			list.Add(viewerMasterPageSelectionControl);
			return list;
		}
	}

	private CatalogConnectionSettings CurrentCatalog
	{
		get
		{
			return ViewState["CurrentCatalog"] as CatalogConnectionSettings;
		}
		set
		{
			ViewState["CurrentCatalog"] = value;
		}
	}

	private CatalogShareSettings DefaultCatalogSettings
	{
		get
		{
			object obj = ViewState["catalogSettings"];
			if (obj != null)
			{
				return obj as CatalogShareSettings;
			}
			return null;
		}
		set
		{
			ViewState["catalogSettings"] = value;
		}
	}

	private CatalogTaxonomyFieldSettings TaxFieldSetting
	{
		get
		{
			object obj = ViewState["taxfieldSettings"];
			if (obj != null)
			{
				return obj as CatalogTaxonomyFieldSettings;
			}
			return null;
		}
		set
		{
			ViewState["taxfieldSettings"] = value;
		}
	}

	private string ErrorPageMsg
	{
		get
		{
			return errorPageMsg;
		}
		set
		{
			errorPageMsg = value;
			pageStatus.AddStatus("", value, SPPageStatusColor.Red);
		}
	}

	private string WarningPageMsg
	{
		set
		{
			pageStatus.AddStatus("", value, SPPageStatusColor.Red);
		}
	}

	private PageUIMode UIMode
	{
		get
		{
			object obj = ViewState["UIMode"];
			if (obj != null)
			{
				return (PageUIMode)obj;
			}
			return PageUIMode.Display;
		}
		set
		{
			ViewState["UIMode"] = value;
		}
	}

	protected string ListID
	{
		get
		{
			string text = base.Request.QueryString["id"];
			if (!string.IsNullOrEmpty(text))
			{
				return text;
			}
			return string.Empty;
		}
	}

	protected string ListUrl
	{
		get
		{
			string text = base.Request.QueryString["name"];
			if (!string.IsNullOrEmpty(text))
			{
				return SPHttpUtility.UrlKeyValueDecode(text);
			}
			return string.Empty;
		}
	}

	protected override SPBasePermissions RightsRequired => SPBasePermissions.ManagePermissions | SPBasePermissions.ManageWeb;

	private string MoveDownScript
	{
		get
		{
			string value = fieldPicker.ClientID + "_m";
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("\r\n                        function MoveDown()\r\n                        {\r\n                            var listBox = document.getElementById('");
			stringBuilder.Append(pkselectResult.ClientID);
			stringBuilder.Append("');\r\n                            var i = listBox.selectedIndex;\r\n                            if (i != -1 && i < listBox.options.length - 1)\r\n                            {\r\n                                var li = listBox.options[i];\r\n                                listBox.options[i] = null;\r\n                                listBox.options.add(li, i + 1);\r\n                                listBox.selectedIndex = i + 1;\r\n                                OnSelectResultChanged();\r\n                GipSetHiddenControlValue(");
			stringBuilder.Append(value);
			stringBuilder.Append(");\r\n                            }\r\n                        }");
			return stringBuilder.ToString();
		}
	}

	private string MoveUpScript
	{
		get
		{
			string value = fieldPicker.ClientID + "_m";
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("\r\n                        function MoveUp()\r\n                        {\r\n                            var listBox = document.getElementById('");
			stringBuilder.Append(pkselectResult.ClientID);
			stringBuilder.Append("');\r\n                            var i = listBox.selectedIndex;\r\n                            if (i > 0)\r\n                            {\r\n                                var li = listBox.options[i];\r\n                                listBox.options[i] = null;\r\n                                listBox.options.add(li, i - 1);\r\n                                listBox.selectedIndex = i - 1;   \r\n                                OnSelectResultChanged();                             \r\n                                GipSetHiddenControlValue(");
			stringBuilder.Append(value);
			stringBuilder.Append(");\r\n                            }\r\n                        }");
			return stringBuilder.ToString();
		}
	}

	private string AdjustEnablementOfButtonsScript
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("\r\n                        function AdjustEnablementOfButtons()\r\n                        {\r\n                            var listBox = document.getElementById('");
			stringBuilder.Append(pkselectResult.ClientID);
			stringBuilder.Append("');\r\n                            var i = listBox.selectedIndex;\r\n                            document.getElementById('");
			stringBuilder.Append(moveUpButton.ClientID);
			stringBuilder.Append("').disabled = (i < 1);\r\n                            document.getElementById('");
			stringBuilder.Append(moveDownButton.ClientID);
			stringBuilder.Append("').disabled = (i == -1) || (i >= listBox.options.length - 1);\r\n                    ");
			stringBuilder.Append("}");
			return stringBuilder.ToString();
		}
	}

	private PublishingPage CreateCatalogRollupPage(TermSetItem taggingItem)
	{
		string pageBaseName = string.Empty;
		if (taggingItem != null)
		{
			pageBaseName = taggingItem.Name;
		}
		string selectedValue = rollupMasterPageSelectionControl.SelectedValue;
		if (editableRollupMasterPageItem == null)
		{
			editableRollupMasterPageItem = AssociatedFile.GetEditableListItem(base.Site.RootWeb, selectedValue);
		}
		return FriendlyUrlUtilities.CreateSharedCategoryPage(base.Site, base.CurrentPublishingWeb, CurrentCatalog, editableRollupMasterPageItem, pageBaseName);
	}

	private PublishingPage CreateCatalogViewerPage(TermSetItem taggingItem)
	{
		string pageBaseName = string.Empty;
		if (taggingItem != null)
		{
			pageBaseName = taggingItem.Name;
		}
		string selectedValue = viewerMasterPageSelectionControl.SelectedValue;
		if (editableViewerMasterPageItem == null)
		{
			editableViewerMasterPageItem = AssociatedFile.GetEditableListItem(base.Site.RootWeb, selectedValue);
		}
		return FriendlyUrlUtilities.CreateCatalogViewerPage(base.Site, base.CurrentPublishingWeb, CurrentCatalog, editableViewerMasterPageItem, pageBaseName);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		try
		{
			sourceUrl = "ManageCatalogSources.aspx";
			catalogConfig = new CatalogConnectionManager(base.Site);
			taxSession = new TaxonomySession(base.Site, updateCache: true);
			try
			{
				managedNavEnabled = FriendlyUrlUtilities.ConfigureNavigationTermPicker(parentNavTermControl);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2160330u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogSourcePage.OnLoad; Exception when configuring managed nav: {0}", ex.Message);
				managedNavEnabled = false;
			}
			if (!base.IsPostBack)
			{
				if (base.Site.Features[Microsoft.SharePoint.Taxonomy.FeatureIds.SmallBusinessWebsite] != null)
				{
					throw new InvalidOperationException(Resources.GetString("IBPCFeatureNotAvailable"));
				}
				InitializeCatalogInfo();
				managedProperties = PublishingCatalogUtility.GetManagedPropertiesPropertyNamesForCatalog(base.Site, CurrentCatalog.IsSite ? null : CurrentCatalog);
				catalogNameLabel.Text = SPHttpUtility.HtmlEncode(CurrentCatalog.CatalogName);
				aboutMissingSections.Visible = UIMode == PageUIMode.Edit;
				if (UIMode == PageUIMode.Add)
				{
					InitializeControlsForAdd();
				}
				else
				{
					InitializeControlsForEdit();
					string text = SPUtility.ConcatUrls(SPUtility.GetWebLayoutsFolder(base.Web), "termstoremanager.aspx");
					missingSectionDescription.Text = SPHttpUtility.NoEncode(string.Format(CultureInfo.CurrentUICulture, (string)GetGlobalResourceObject("cms", "catalogconnection_additionalsection_desc"), new object[1] { text }));
				}
				if (!managedNavEnabled)
				{
					WarningPageMsg = Resources.GetString("CatalogConnectionNoManagedNavWarning");
					rootLocationRadioButton.Enabled = false;
					termLocationRadioButton.Enabled = false;
				}
			}
			else
			{
				parentNavTermValidator.ValidationCallback = ParentNavTermValidationCallback;
				landingPageValidation.ValidationCallback = UseExistingRollUpPageValidationCallback;
				viewerPageValidation.ValidationCallback = UseExistingViewerPageValidationCallback;
			}
			string text2 = string.Empty;
			if (taggingTaxonomyItemPicker.Visible)
			{
				if (!ConnectionConfigUtilities.ConfigureTaggingTermPicker(taxSession, taggingTaxonomyItemPicker, TaxFieldSetting, !base.IsPostBack))
				{
					taggingTermValidation.Visible = true;
					taggingTermValidation.InnerHtml = Resources.GetString("CatalogConnectionTaggingTermValidation");
				}
				else
				{
					text2 = ConnectionConfigUtilities.GetSampleTermPath(taxSession, taggingTaxonomyItemPicker);
				}
			}
			if (!base.IsPostBack)
			{
				string text3 = ((UIMode == PageUIMode.Add) ? SPContext.Current.Web.Url : base.Site.MakeFullUrl(CurrentCatalog.ConnectedWebServerRelativeUrl));
				if (string.IsNullOrWhiteSpace(text2))
				{
					rewriteRulePrefix.Text = Resources.GetFormattedString("CatalogConnectionUrlRewriteDefaultBase", text3);
				}
				else
				{
					rewriteRulePrefix.Text = Resources.GetFormattedString("CatalogConnectionUrlRewriteCustomBase", text3, text2);
				}
				rewriteRulePrefix2.Text = text3 + "/";
				rewriteRulePrefix3.Text = rewriteRulePrefix.Text;
			}
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(824401u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogSourcePage.OnLoad; Exception: {0}", ex2.Message);
			ErrorPageMsg = ex2.Message;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2160331u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CatalogSourcePage.OnLoad; Unknown Exception: {0}", ex3.Message);
			ErrorPageMsg = ex3.Message;
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		if (UIMode == PageUIMode.Edit || UIMode == PageUIMode.Add)
		{
			RegisterStartupScripts();
		}
		base.Render(writer);
	}

	protected void RedrawTaxonomyItemPicker(object sender, EventArgs e)
	{
		if (DefaultCatalogSettings == null || DefaultCatalogSettings.TaxonomyFieldMap == null || DefaultCatalogSettings.TaxonomyFieldMap.Count <= 0)
		{
			return;
		}
		try
		{
			TaxFieldSetting = DefaultCatalogSettings.TaxonomyFieldMap.Single((CatalogTaxonomyFieldSettings field) => field.FieldManagedPropertyName == taggingFieldDropdown.SelectedValue);
			if (TaxFieldSetting != null)
			{
				if (!ConnectionConfigUtilities.ConfigureTaggingTermPicker(taxSession, taggingTaxonomyItemPicker, TaxFieldSetting, selectTerm: true))
				{
					taggingTermValidation.Visible = true;
					taggingTermValidation.InnerHtml = Resources.GetString("CatalogConnectionTaggingTermValidation");
				}
				else
				{
					taggingTermValidation.Visible = false;
					taggingTermValidation.InnerHtml = string.Empty;
				}
			}
		}
		catch (Exception)
		{
		}
	}

	private void ParentNavTermValidationCallback(DelegateValidationControl validationControl)
	{
		if (UIMode == PageUIMode.Add && fullConnection.Checked)
		{
			if (!parentNavTermControl.Validate(out var reason))
			{
				validationControl.IsValid = false;
				validationControl.ErrorMessage = reason;
			}
			else if (!rootLocationRadioButton.Checked && string.IsNullOrEmpty(parentNavTermControl.Text))
			{
				validationControl.ErrorMessage = Resources.GetString("CatalogConnectionNavValidation");
				validationControl.IsValid = false;
			}
		}
	}

	private void InitializeCatalogInfo()
	{
		CurrentCatalog = catalogConfig.GetCatalogConnectionSettings(ListUrl);
		if (CurrentCatalog == null)
		{
			UIMode = PageUIMode.Add;
			CurrentCatalog = CatalogDiscovery.GetCatalogInfoFromSearch(ListUrl);
			DefaultCatalogSettings = CatalogShareSettings.GetCatalogShareSettings(CurrentCatalog.CatalogSettings);
		}
		else
		{
			UIMode = PageUIMode.Edit;
			CatalogConnectionSettings catalogInfoFromSearch = CatalogDiscovery.GetCatalogInfoFromSearch(ListUrl);
			DefaultCatalogSettings = CatalogShareSettings.GetCatalogShareSettings(catalogInfoFromSearch.CatalogSettings);
		}
	}

	private void InitializeControlsForAdd()
	{
		taggingFieldValidation.Visible = false;
		taggingTermValidation.Visible = false;
		string missingPropertyName = string.Empty;
		rootLocationRadioButton.Checked = true;
		bool flag = EnsureTaggingFieldsInSearch(out missingPropertyName);
		PopulateTaggingFieldDropDown(flag);
		if (flag)
		{
			taggingFieldDropdown.SelectedValue = TaxFieldSetting.FieldManagedPropertyName;
			taggingFieldDropdown.AutoPostBack = true;
			taggingTaxonomyItemPickerGlobal.Visible = false;
			if (!string.IsNullOrEmpty(missingPropertyName))
			{
				taggingFieldValidation.Visible = true;
				taggingFieldValidation.InnerHtml = Resources.GetFormattedString("CatalogConnectionMissingSomeTaxonomyFieldInSearch", missingPropertyName);
			}
		}
		else
		{
			taggingTaxonomyItemPicker.Visible = false;
			taggingTaxonomyItemPickerGlobal.Visible = true;
			taggingTermValidation.Visible = true;
			taggingFieldValidation.Visible = true;
			taggingFieldValidation.InnerHtml = Resources.GetFormattedString("CatalogConnectionMissingTaxonomyFieldInSearch", missingPropertyName);
			taggingTermValidation.InnerHtml = Resources.GetString("CatalogConnectionMissingTaxonomyHierarchy");
		}
		string[] selectedProperties = InitializePublishedURLRewriteRule();
		InitPropertyDropDownLists(selectedProperties);
		bool flag2 = true;
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				flag2 = base.Site.RootWeb.DoesUserHavePermissions(CommonUtilities.DesignerRequiredRightsMask);
			}
			catch (UnauthorizedAccessException ex)
			{
				ULS.SendTraceTag(2160332u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CatalogSourcePage: User in {0} has no rights to create page layouts. {1}", base.Web.Url, ex.Message);
				flag2 = false;
			}
		}
		if (!flag2)
		{
			autocreateLandingPage.Enabled = false;
			autocreateViewerPage.Enabled = false;
			pickLandingPage.Checked = true;
			pickViewerPage.Checked = true;
		}
		List<DropDownListWithDetails.ItemInfo> masterPagesDataList = DesignUtilities.GetMasterPagesDataList(base.Site, useAspNetMasterPageUrl: false);
		rollupMasterPageSelectionControl.DataList = masterPagesDataList.ToArray();
		viewerMasterPageSelectionControl.DataList = masterPagesDataList.ToArray();
	}

	private void PopulateTaggingFieldDropDown(bool useSharedCatalogProperties)
	{
		if (useSharedCatalogProperties)
		{
			foreach (CatalogTaxonomyFieldSettings item in DefaultCatalogSettings.TaxonomyFieldMap)
			{
				taggingFieldDropdown.Items.Add(new ListItem(item.FieldDisplayName, item.FieldManagedPropertyName));
				if (TaxFieldSetting == null)
				{
					TaxFieldSetting = item;
				}
				if (item.IsSelected)
				{
					TaxFieldSetting = item;
				}
			}
			return;
		}
		if (managedProperties == null || managedProperties.Count <= 0)
		{
			return;
		}
		foreach (Refinement value in managedProperties.Values)
		{
			taggingFieldDropdown.Items.Add(new ListItem(value.RefinementName, value.RefinementValue));
		}
	}

	private bool EnsureTaggingFieldsInSearch(out string missingPropertyName)
	{
		bool flag = DefaultCatalogSettings != null && DefaultCatalogSettings.TaxonomyFieldMap != null && DefaultCatalogSettings.TaxonomyFieldMap.Count > 0;
		missingPropertyName = string.Empty;
		if (flag && managedProperties != null && managedProperties.Count > 0)
		{
			int num = DefaultCatalogSettings.TaxonomyFieldMap.Count;
			foreach (CatalogTaxonomyFieldSettings item in DefaultCatalogSettings.TaxonomyFieldMap)
			{
				if (!managedProperties.ContainsKey(item.FieldManagedPropertyName))
				{
					if (item.IsSelected)
					{
						missingPropertyName = item.FieldManagedPropertyName;
						num = 0;
						break;
					}
					missingPropertyName = missingPropertyName + item.FieldManagedPropertyName + ",";
					num = checked(num - 1);
				}
			}
			flag = num > 0;
		}
		return flag;
	}

	private string[] InitializePublishedURLRewriteRule()
	{
		string[] array = ((DefaultCatalogSettings != null && DefaultCatalogSettings.FurlFields != null) ? DefaultCatalogSettings.FurlFields.ToArray() : null);
		if (array == null || array.Length <= 0)
		{
			useDefaultURLRewriteRadio.Enabled = false;
			pickURLRewriteRadio.Checked = true;
		}
		else
		{
			rewritingRuleLabel.Text = CatalogConnectionSettings.GetCatalogRuleFromPrimaryKeyProperties(array);
			staticRewritingRuleLabel.Text = rewritingRuleLabel.Text;
			editURLManuallyInput.Text = rewritingRuleLabel.Text;
		}
		return array;
	}

	private void InitializeControlsForEdit()
	{
		EnsureChildControls();
		foreach (Control item in SectionsNotAvailableToEdit)
		{
			item.Visible = false;
		}
		string[] catalogItemPrimaryKeyProperties = CurrentCatalog.GetCatalogItemPrimaryKeyProperties();
		InitPropertyDropDownLists(catalogItemPrimaryKeyProperties);
		pickURLRewriteRadio.Checked = true;
		rewritingRuleLabel.Text = ((CurrentCatalog.IsManualCatalogItemUrlRewriteTemplate || string.IsNullOrWhiteSpace(CurrentCatalog.CatalogItemUrlRewriteTemplate)) ? string.Empty : CurrentCatalog.CatalogItemUrlRewriteTemplate);
		useDefaultURLRewriteRadio.Attributes.Add("style", "display:none");
		if (CurrentCatalog.RewriteCatalogItemUrls)
		{
			urlRewriteRadioButton.Checked = true;
		}
		else
		{
			noURLRewriteRadioButton.Checked = true;
		}
		if (CurrentCatalog.IsManualCatalogItemUrlRewriteTemplate)
		{
			editURLManuallyCheckbox.Checked = true;
			editURLManuallyInput.Text = CurrentCatalog.CatalogItemUrlRewriteTemplate;
			pickURLRewriteRadio.Checked = false;
			defaultPropertiesValidation.Visible = false;
		}
		if (!string.IsNullOrEmpty(CurrentCatalog.CatalogTaxonomyManagedProperty))
		{
			taggingFieldDropdown.Items.Add(new ListItem(CurrentCatalog.CatalogTaxonomyManagedProperty, CurrentCatalog.CatalogTaxonomyManagedProperty));
			taggingFieldDropdown.Enabled = false;
		}
		else
		{
			PopulateTaggingFieldDropDown(EnsureTaggingFieldsInSearch(out var _));
		}
	}

	private bool InitPropertyDropDownLists(string[] selectedProperties)
	{
		bool result = false;
		if (CurrentCatalog != null)
		{
			if (managedProperties == null)
			{
				return result;
			}
			foreach (KeyValuePair<string, Refinement> managedProperty in managedProperties)
			{
				fieldPicker.AddChoice(managedProperty.Value.RefinementValue, managedProperty.Value.RefinementName, string.Empty, Resources.GetString("GroupItemPickerGroupAll"));
			}
			if (selectedProperties != null)
			{
				string text = string.Empty;
				result = true;
				foreach (string text2 in selectedProperties)
				{
					if (managedProperties.ContainsKey(text2) && managedProperties[text2] != null)
					{
						fieldPicker.AddInitialSelection(managedProperties[text2].RefinementValue, managedProperties[text2].RefinementName);
					}
					else
					{
						text = text + text2 + ", ";
					}
				}
				if (!string.IsNullOrEmpty(text))
				{
					defaultPropertiesValidation.InnerHtml = Resources.GetFormattedString("CatalogConnectionDefaultPropertiesMissingWarning", text.Trim().Trim(','));
					result = false;
				}
			}
		}
		moveUpButton.OnClientClick = "MoveUp(); return false;";
		moveDownButton.OnClientClick = "MoveDown(); return false;";
		return result;
	}

	private void RegisterStartupScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("var controlsToToggle = new Array();");
		for (int i = 0; i < ControlsNotAvailableForBasic.Count; i = checked(i + 1))
		{
			if (ControlsNotAvailableForBasic[i] != null)
			{
				stringBuilder.AppendFormat("controlsToToggle[{0}] = \"{1}\";", i.ToString(CultureInfo.InvariantCulture), ControlsNotAvailableForBasic[i].ClientID);
			}
		}
		SPPageContentManager.RegisterStartupScript(Page, typeof(CatalogSourcePage), "controlsToToggleVar", stringBuilder.ToString());
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__MoveDown__", MoveDownScript);
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__MoveUp__", MoveUpScript);
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__EnableButtons__", AdjustEnablementOfButtonsScript);
	}

	private void UseExistingRollUpPageValidationCallback(DelegateValidationControl validationControl)
	{
		if (pickLandingPage.Checked)
		{
			categoryPage = ValidateExistingPage(rollupPageSelector.AssetUrl, validationControl, isCategoryPage: true);
		}
	}

	private void UseExistingViewerPageValidationCallback(DelegateValidationControl validationControl)
	{
		if (pickViewerPage.Checked)
		{
			viewerPage = ValidateExistingPage(viewerPageSelector.AssetUrl, validationControl, isCategoryPage: false);
		}
	}

	private PublishingPage ValidateExistingPage(string pageUrl, DelegateValidationControl validationControl, bool isCategoryPage)
	{
		PublishingPage publishingPage = null;
		string resourceName = (isCategoryPage ? "CatalogConnectionExistingrollupValidation" : "CatalogConnectionExistingItemValidation");
		string errorMessage = Resources.GetString(resourceName);
		if (!string.IsNullOrEmpty(pageUrl))
		{
			try
			{
				publishingPage = base.CurrentPublishingWeb.GetPublishingPage(pageUrl);
			}
			catch (SPException)
			{
			}
			catch (FileNotFoundException)
			{
			}
			catch (ArgumentException)
			{
			}
		}
		if (publishingPage != null)
		{
			validationControl.IsValid = true;
		}
		else
		{
			validationControl.IsValid = false;
			validationControl.ErrorMessage = errorMessage;
		}
		return publishingPage;
	}

	private void ValidateManualUrlRule()
	{
		if (editURLManuallyCheckbox.Checked)
		{
			editURLManuallyInput.Text = editURLManuallyInput.Text.Trim();
			if (string.IsNullOrEmpty(editURLManuallyInput.Text))
			{
				ErrorPageMsg = Resources.GetString("IBCatalogDiscoveryInvalidUrlTemplate");
			}
		}
	}

	private bool ValidateInputBeforeSave(out NavigationTermSetItem parentNavItem, out TermSetItem taggingItem)
	{
		parentNavItem = null;
		taggingItem = null;
		if (CurrentCatalog == null)
		{
			ErrorPageMsg = Resources.GetString("IBCatalogDiscoveryUpdateCatalogError");
			return false;
		}
		if (ErrorPageMsg != null || !Page.IsValid)
		{
			return false;
		}
		ValidateManualUrlRule();
		if (fullConnection.Checked && UIMode == PageUIMode.Add && managedNavEnabled)
		{
			parentNavItem = ConnectionConfigUtilities.GetSelectedNavigationTermSetItem(taxSession, parentNavTermControl);
			if (parentNavItem != null)
			{
				if (!rootLocationRadioButton.Checked && !(parentNavItem is NavigationTerm))
				{
					ErrorPageMsg = Resources.GetString("CatalogConnectionNavValidation");
				}
				else
				{
					if (taggingTaxonomyItemPicker.Visible)
					{
						taggingItem = ConnectionConfigUtilities.GetSelectedTermSetItems(taxSession, taggingTaxonomyItemPicker, getContextNav: false);
					}
					else
					{
						taggingItem = taggingTaxonomyItemPickerGlobal.GetSelectedObject(taxSession) as TermSetItem;
					}
					if (taggingItem == null)
					{
						ErrorPageMsg = Resources.GetString("CatalogConnectionTagValidation");
					}
				}
			}
		}
		return string.IsNullOrEmpty(ErrorPageMsg);
	}

	protected void BtnSaveClick(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		TermSetItem taggingItem = null;
		NavigationTermSetItem parentNavItem = null;
		if (!ValidateInputBeforeSave(out parentNavItem, out taggingItem))
		{
			return;
		}
		try
		{
			if ((fullConnection.Checked && UIMode == PageUIMode.Add) || UIMode == PageUIMode.Edit)
			{
				CurrentCatalog.RewriteCatalogItemUrls = urlRewriteRadioButton.Checked;
				if (parentNavItem != null)
				{
					CurrentCatalog.CatalogNavigationTerm = parentNavItem.Id.ToString();
					CurrentCatalog.IsReusedWithPinning = pinTermSetCheckbox.Checked;
				}
				if (CurrentCatalog.RewriteCatalogItemUrls)
				{
					string catalogRuleFromPrimaryKeyProperties = CatalogConnectionSettings.GetCatalogRuleFromPrimaryKeyProperties(fieldPicker.SelectedIds.Cast<string>().ToArray());
					CurrentCatalog.IsManualCatalogItemUrlRewriteTemplate = editURLManuallyCheckbox.Checked;
					CurrentCatalog.CatalogItemUrlRewriteTemplate = (editURLManuallyCheckbox.Checked ? SPHttpUtility.HtmlEncode(editURLManuallyInput.Text) : (pickURLRewriteRadio.Checked ? catalogRuleFromPrimaryKeyProperties : staticRewritingRuleLabel.Text));
					CurrentCatalog.CatalogTaxonomyManagedProperty = taggingFieldDropdown.SelectedValue;
				}
				else
				{
					CurrentCatalog.CatalogTaxonomyManagedProperty = string.Empty;
					CurrentCatalog.IsManualCatalogItemUrlRewriteTemplate = false;
					CurrentCatalog.CatalogItemUrlRewriteTemplate = string.Empty;
				}
			}
			if (UIMode == PageUIMode.Add)
			{
				CurrentCatalog.ConnectedWebServerRelativeUrl = base.Web.ServerRelativeUrl;
				CurrentCatalog.ConnectedWebId = base.Web.ID;
				catalogConfig.AddCatalogConnection(CurrentCatalog);
			}
			else
			{
				if (string.IsNullOrEmpty(CurrentCatalog.ConnectedWebServerRelativeUrl))
				{
					CurrentCatalog.ConnectedWebServerRelativeUrl = base.Web.ServerRelativeUrl;
					CurrentCatalog.ConnectedWebId = base.Web.ID;
				}
				catalogConfig.UpdateCatalogConnection(CurrentCatalog);
			}
			catalogConfig.Update();
			if (fullConnection.Checked && UIMode == PageUIMode.Add)
			{
				PublishingPage publishingPage = null;
				if (autocreateLandingPage.Enabled && autocreateLandingPage.Checked)
				{
					categoryPage = CreateCatalogRollupPage(taggingItem);
				}
				if (autocreateViewerPage.Enabled && autocreateViewerPage.Checked)
				{
					publishingPage = CreateCatalogViewerPage(taggingItem);
				}
				else if (viewerPage != null)
				{
					publishingPage = viewerPage;
				}
				if (managedNavEnabled)
				{
					FriendlyUrlUtilities.CreateRollupHierarchy(base.CurrentPublishingWeb, parentNavItem, taggingItem, pinTermSetCheckbox.Checked, categoryPage, includeParentCheckbox.Checked, publishingPage);
				}
			}
		}
		catch (Exception ex)
		{
			ErrorPageMsg = ex.Message;
			return;
		}
		SPUtility.Redirect(sourceUrl, SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource, Context);
	}

	protected void CancelButtonClick(object sender, EventArgs e)
	{
		SPUtility.Redirect(sourceUrl, SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource, Context);
	}

	protected void ValidateRollupMaster(object sender, ServerValidateEventArgs e)
	{
		string selectedValue = rollupMasterPageSelectionControl.SelectedValue;
		if (editableRollupMasterPageItem == null)
		{
			editableRollupMasterPageItem = AssociatedFile.GetEditableListItem(base.Site.RootWeb, selectedValue);
		}
		string text = DesignUtilities.ValidateMasterPageFile(selectedValue, editableRollupMasterPageItem);
		if (!string.IsNullOrEmpty(text))
		{
			masterValidation1.ErrorMessage = Resources.GetString(text);
			e.IsValid = false;
		}
	}

	protected void ValidateViewerMaster(object sender, ServerValidateEventArgs e)
	{
		string selectedValue = viewerMasterPageSelectionControl.SelectedValue;
		if (editableViewerMasterPageItem == null)
		{
			editableViewerMasterPageItem = AssociatedFile.GetEditableListItem(base.Site.RootWeb, selectedValue);
		}
		string text = DesignUtilities.ValidateMasterPageFile(selectedValue, editableViewerMasterPageItem);
		if (!string.IsNullOrEmpty(text))
		{
			masterValidation2.ErrorMessage = Resources.GetString(text);
			e.IsValid = false;
		}
	}
}
