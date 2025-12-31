using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class AreaChromeSettingsPage : BasePublishingPage
{
	private const string MinimalMasterUrl = "_catalogs/masterpage/minimal.master";

	private const string AdditionalSupportedMasterpagesKey = "AdditionalSupportedMasterPages";

	protected RadioButtonWithChild inheritChromeRadioButton;

	protected RadioButtonWithChild selectChromeRadioButton;

	protected CheckBox resetSubSitesCheckBox;

	protected DropDownListWithDetails masterPageSelectionControl;

	private Dictionary<int, DropDownListWithDetails> channelSpecificMasterPageSelectionControlDictionary;

	private DeviceChannelCollection deviceChannelDictionary;

	protected Control invalidMasterUrlWarning;

	protected Control mspxMobileFeatureIsOnWarning;

	protected Label mspxMobileFeatureIsOnWarningMessage;

	protected RadioButtonWithChild inheritSystemMasterPageRadioButton;

	protected RadioButtonWithChild selectSystemMasterPageRadioButton;

	protected CheckBox resetSystemMasterPageSubSitesCheckBox;

	protected DropDownListWithDetails systemMasterPageSelectionControl;

	protected RadioButtonWithChild inheritAlternateCssRadioButton;

	protected RadioButtonWithChild useWssCssRadioButton;

	protected RadioButtonWithChild selectAlternateCssRadioButton;

	protected CheckBox resetAlternateCssSubSitesCheckBox;

	protected AssetUrlSelector alternateCssSelector;

	protected Button BtnCancel;

	protected Control invalidSystemMasterPageWarning;

	protected CheckBox inheritThemeCheckbox;

	protected CheckBox resetThemeSubSitesCheckBox;

	public static readonly SPBasePermissions RequiredRightsMask = SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.ApplyThemeAndBorder | SPBasePermissions.ApplyStyleSheets;

	private DropDownListWithDetails.ItemInfo[] dataList;

	private DropDownListWithDetails.ItemInfo[] dataListWithFollowDefaultChannel;

	private IEnumerable<DeviceChannel> orderedDeviceChannels;

	private bool? isPublishingMobileFeatureEnabled = null;

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	private bool IsPublishingMobileFeatureEnabled
	{
		get
		{
			if (!isPublishingMobileFeatureEnabled.HasValue)
			{
				isPublishingMobileFeatureEnabled = Microsoft.SharePoint.Publishing.Mobile.Utilities.IsPublishingMobileFeatureEnabled(SPContext.Current.Site);
			}
			return isPublishingMobileFeatureEnabled.Value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreInit(EventArgs e)
	{
		base.RequiresHighReliability = true;
		base.OnPreInit(e);
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (IsPublishingMobileFeatureEnabled)
		{
			PublishingSite publishingSite = new PublishingSite(SPContext.Current.Site);
			deviceChannelDictionary = publishingSite.DeviceChannels;
			CreateChannelSpecificControls();
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		Unit width = new Unit(Resources.GetString("MasterPageSelectionControlWidth"), CultureInfo.InvariantCulture);
		if (IsPublishingMobileFeatureEnabled)
		{
			foreach (string key in deviceChannelDictionary.Keys)
			{
				if (!string.IsNullOrEmpty(key) && !Microsoft.SharePoint.Publishing.Mobile.Utilities.IsDefaultChannel(key) && deviceChannelDictionary.Keys.Contains(key))
				{
					DropDownListWithDetails dropDownListWithDetails = channelSpecificMasterPageSelectionControlDictionary[deviceChannelDictionary[key].ID];
					dropDownListWithDetails.Width = width;
				}
			}
		}
		masterPageSelectionControl.Width = width;
		systemMasterPageSelectionControl.Width = width;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
		if (!Page.IsPostBack)
		{
			LoadValues();
			if (base.Web.Webs.Count == 0)
			{
				resetSystemMasterPageSubSitesCheckBox.Visible = false;
				resetSubSitesCheckBox.Visible = false;
				resetAlternateCssSubSitesCheckBox.Visible = false;
				if (resetThemeSubSitesCheckBox != null)
				{
					resetThemeSubSitesCheckBox.Visible = false;
				}
			}
		}
		ConfigureCancelButton(BtnCancel);
	}

	private static bool IsMinimalMasterPage(string value)
	{
		if (!string.IsNullOrEmpty(value))
		{
			return value.EndsWith("_catalogs/masterpage/minimal.master", StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	private void InitDataList()
	{
		IEnumerable<PageLayout> masterPageLayouts = GetMasterPageLayouts(base.Site.IsSmallBusinessWebsite());
		if (masterPageLayouts.Count() <= 0)
		{
			throw new SPException(Resources.GetString("ErrorCannotFindPublishingMasterPages"));
		}
		List<DropDownListWithDetails.ItemInfo> list = new List<DropDownListWithDetails.ItemInfo>(checked(masterPageLayouts.Count() + 1));
		bool flag = IsMinimalMasterPage(base.CurrentPublishingWeb.MasterUrl.Value) || IsMinimalMasterPage(base.CurrentPublishingWeb.CustomMasterUrl.Value) || (base.Web.AllProperties.ContainsKey("AdditionalSupportedMasterPages") && IsMinimalMasterPage(base.Web.AllProperties["AdditionalSupportedMasterPages"] as string));
		foreach (PageLayout item2 in masterPageLayouts)
		{
			if (flag || !IsMinimalMasterPage(item2.ServerRelativeUrl))
			{
				DropDownListWithDetails.ItemInfo item = default(DropDownListWithDetails.ItemInfo);
				if (item2.ListItem.HasPublishedVersion)
				{
					item.DescriptionHtml = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(item2.Description);
				}
				item.Name = item2.MasterPageUIDisplayName;
				if (!string.IsNullOrEmpty(item2.PreviewImageUrl))
				{
					item.PreviewImageUrl = item2.PreviewImageUrl;
				}
				else
				{
					item.PreviewImageUrl = CommonUtilities.GetDefaultPageLayoutPreviewImageUrl(base.Site);
				}
				item.Value = item2.ServerRelativeUrl;
				list.Add(item);
			}
		}
		dataList = list.ToArray();
		list.Insert(0, new DropDownListWithDetails.ItemInfo
		{
			Name = Resources.GetString("MobileSettingsFollowDefaultChannel")
		});
		dataListWithFollowDefaultChannel = list.ToArray();
	}

	private IEnumerable<PageLayout> GetMasterPageLayouts(bool isSmallBusinessWebsiteFeatureEnabled)
	{
		if (isSmallBusinessWebsiteFeatureEnabled)
		{
			IEnumerable<PageLayout> masterPageLayoutsHavingPublishedVersion = GetMasterPageLayoutsHavingPublishedVersion();
			DesignPackageInfo info = DesignPackageUtilities.GetCurrentlyAppliedPackage(base.Site);
			string currentlyAppliedPackageUrl = base.Site.GetSmallBusinessCurrentlyAppliedPackageUrl(info);
			return from PageLayout masterLayout in masterPageLayoutsHavingPublishedVersion
				where (!info.IsPackageAppliedInSmallBusinessWebsite(base.Site) && !DesignPackageUtilities.IsAssetPartOfInstalledDesigns(masterLayout.ServerRelativeUrl)) || (info.IsPackageAppliedInSmallBusinessWebsite(base.Site) && DesignPackageUtilities.IsAssetPartOfCurrentPackageOrSharepointPackage(masterLayout.ServerRelativeUrl, currentlyAppliedPackageUrl))
				select masterLayout;
		}
		return GetMasterPageLayoutsHavingPublishedVersion();
	}

	private IEnumerable<PageLayout> GetMasterPageLayoutsHavingPublishedVersion()
	{
		IEnumerable<PageLayout> masterPageLayouts = new PublishingSite(base.Site).GetMasterPageLayouts(excludeObsolete: true, base.Web.UIVersion, includeOnlyPublishedItems: true);
		return masterPageLayouts.Where((PageLayout masterPage) => masterPage.ListItem.HasPublishedVersion);
	}

	private void LoadValues()
	{
		EnsureChildControls();
		InitDataList();
		PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
		NonPostBackInitMasterPageSettingControls(currentPublishingWeb.CustomMasterUrl.IsInheriting, currentPublishingWeb.CustomMasterUrl.Value, currentPublishingWeb.IsRoot, inheritChromeRadioButton, selectChromeRadioButton, resetSubSitesCheckBox, masterPageSelectionControl, invalidMasterUrlWarning);
		NonPostBackInitMasterPageSettingControls(currentPublishingWeb.MasterUrl.IsInheriting, currentPublishingWeb.MasterUrl.Value, currentPublishingWeb.IsRoot, inheritSystemMasterPageRadioButton, selectSystemMasterPageRadioButton, resetSystemMasterPageSubSitesCheckBox, systemMasterPageSelectionControl, invalidSystemMasterPageWarning);
		InitAlternateCssSettingControls(currentPublishingWeb.AlternateCssUrl.IsInheriting, currentPublishingWeb.AlternateCssUrl.Value, currentPublishingWeb.IsRoot, inheritAlternateCssRadioButton, useWssCssRadioButton, selectAlternateCssRadioButton, resetAlternateCssSubSitesCheckBox, alternateCssSelector);
		InitThemeInheritanceControls(currentPublishingWeb.ThemedCssFolderUrl.IsInheriting, currentPublishingWeb.IsRoot, inheritThemeCheckbox, resetThemeSubSitesCheckBox);
		if (IsPublishingMobileFeatureEnabled)
		{
			LoadValuesForChannelSpecificControls();
		}
		if (Microsoft.SharePoint.Publishing.Mobile.Utilities.IsmSPXFeatureEnabled(SPContext.Current.Web))
		{
			Dictionary<string, CachedMobileChannelBase> allMobileChannels = CacheManagerFactory.GetManagerForContextSite().MobileCache.AllMobileChannels;
			if (allMobileChannels != null && allMobileChannels.Keys.Count() > 1)
			{
				mspxMobileFeatureIsOnWarning.Visible = true;
				string text = Resources.GetString(ResourceFileType.STSTemplate, "mbrowserredirectFeatureTitle");
				mspxMobileFeatureIsOnWarningMessage.Text = Resources.GetFormattedString("MasterPageSettingsMobileChannelsDisabledWarning", text);
			}
		}
	}

	private void NonPostBackInitMasterPageSettingControls(bool isInherited, string currentSelectionValue, bool isRoot, RadioButtonWithChild inheritRadioButton, RadioButtonWithChild selectRadioButton, CheckBox resetSubSitesCheckBoxParam, DropDownListWithDetails pageSelectionControl, Control invalidSelectionWarning)
	{
		pageSelectionControl.DataList = dataList;
		if (!pageSelectionControl.SetSelectionByValue(currentSelectionValue))
		{
			invalidSelectionWarning.Visible = true;
		}
		if (isRoot)
		{
			isInherited = false;
			inheritRadioButton.Enabled = false;
		}
		inheritRadioButton.Checked = isInherited;
		selectRadioButton.Checked = !isInherited;
		resetSubSitesCheckBoxParam.Checked = false;
	}

	private void InitAlternateCssSettingControls(bool isInherited, string currentSelectionValue, bool isRoot, RadioButtonWithChild inheritRadioButton, RadioButtonWithChild useWssRadioButton, RadioButtonWithChild selectRadioButton, CheckBox resetSubSitesCheckBoxParam, AssetUrlSelector alternateCssSelectorParam)
	{
		uint num = 0u;
		alternateCssSelectorParam.AssetUrl = currentSelectionValue;
		if (isRoot)
		{
			isInherited = false;
			inheritRadioButton.Enabled = false;
		}
		num = ((!isInherited) ? (string.IsNullOrEmpty(currentSelectionValue) ? 1u : 2u) : 0u);
		alternateCssSelectorParam.DefaultOpenLocationUrl = CommonUtilities.ConcatUrls(base.Site.RootWeb.Url, "Style Library");
		inheritRadioButton.Checked = num == 0;
		useWssRadioButton.Checked = num == 1;
		selectRadioButton.Checked = num == 2;
		resetSubSitesCheckBoxParam.Checked = false;
	}

	private void InitThemeInheritanceControls(bool isInheriting, bool isRoot, CheckBox inheritCheckbox, CheckBox resetSubSitesCheckbox)
	{
		if (base.Site.CompatibilityLevel >= 15)
		{
			if (isRoot)
			{
				isInheriting = false;
				inheritCheckbox.Enabled = false;
			}
			inheritCheckbox.Checked = isInheriting;
			resetSubSitesCheckbox.Checked = false;
		}
	}

	protected void ButtonSaveSettings_Click(object sender, EventArgs e)
	{
		ULS.SendTraceTag(913273462u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AreaChromeSettingPage.ButtonSaveSettings_Click: start.");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new InvalidOperationException();
		}
		PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
		if (FinishUrl == null)
		{
			FinishUrl = base.CurrentPublishingWeb.Url;
		}
		Guid siteID = base.Site.ID;
		Guid webID = currentPublishingWeb.Web.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteID);
			using SPWeb web = sPSite.OpenWeb(webID);
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
			ApplyPropertyChanges(publishingWeb);
		});
		ULS.SendTraceTag(913273463u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "AreaChromeSettingPage.ButtonSaveSettings_Click: end.");
		CloseDialogOrRedirectToFinishUrl(SPRedirectFlags.UseSource);
	}

	private void ApplyPropertyChanges(PublishingWeb area)
	{
		if (!base.Web.AllProperties.ContainsKey("AdditionalSupportedMasterPages") && (IsMinimalMasterPage(area.MasterUrl.Value) || IsMinimalMasterPage(area.CustomMasterUrl.Value)))
		{
			base.Web.AllProperties["AdditionalSupportedMasterPages"] = "_catalogs/masterpage/minimal.master";
			base.Web.Update();
		}
		bool hasCustomMasterChangedForChannels = false;
		if (IsPublishingMobileFeatureEnabled)
		{
			if (inheritChromeRadioButton.Checked)
			{
				if (area.CustomMasterUrl is CustomMasterUrlProperty customMasterUrlProperty)
				{
					customMasterUrlProperty.SetMappingsFile = true;
				}
			}
			else
			{
				ApplyDirectChannelSpecificChanges(area, out hasCustomMasterChangedForChannels);
			}
		}
		ApplyPropertyChanges(area.CustomMasterUrl, inheritChromeRadioButton, resetSubSitesCheckBox, masterPageSelectionControl.SelectedValue, hasCustomMasterChangedForChannels);
		ApplyPropertyChanges(area.MasterUrl, inheritSystemMasterPageRadioButton, resetSystemMasterPageSubSitesCheckBox, systemMasterPageSelectionControl.SelectedValue, hasPropertyChangedForAnyChannel: false);
		string selectedValue = string.Empty;
		if (selectAlternateCssRadioButton.Checked)
		{
			selectedValue = alternateCssSelector.AssetUrl;
		}
		ApplyPropertyChanges(area.AlternateCssUrl, inheritAlternateCssRadioButton, resetAlternateCssSubSitesCheckBox, selectedValue, hasPropertyChangedForAnyChannel: false);
		ApplyThemeInheritanceSettingsChanges(area);
	}

	private void ApplyPropertyChanges(InheritableStringProperty property, RadioButtonWithChild inheritRadioButton, CheckBox resetSubSitesCheckBoxParam, string selectedValue, bool hasPropertyChangedForAnyChannel)
	{
		bool flag = inheritRadioButton.Checked;
		bool flag2 = flag != property.IsInheriting;
		bool flag3 = resetSubSitesCheckBoxParam.Checked;
		if (!string.Equals(property.Value, selectedValue, StringComparison.OrdinalIgnoreCase))
		{
			hasPropertyChangedForAnyChannel = true;
		}
		if (flag3 || flag2 || hasPropertyChangedForAnyChannel)
		{
			if (flag)
			{
				property.SetInherit(inherit: true, flag3, FinishUrl, null);
			}
			else
			{
				property.SetValue(selectedValue, flag3, FinishUrl, null);
			}
		}
	}

	private void ApplyThemeInheritanceSettingsChanges(PublishingWeb area)
	{
		if (base.Site.CompatibilityLevel < 15)
		{
			return;
		}
		if (!area.IsRoot)
		{
			if (inheritThemeCheckbox.Checked)
			{
				ULS.SendTraceTag(1406995u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Enabling theme inheritance on web with URL {0}.", area.Url);
				area.ThemedCssFolderUrl.SetInherit(inherit: true, resetThemeSubSitesCheckBox.Checked, FinishUrl, null);
				return;
			}
			ULS.SendTraceTag(1406996u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Disabling theme inheritance on web with URL {0}.", area.Url);
			bool isInheriting = area.ThemedCssFolderUrl.IsInheriting;
			area.ThemedCssFolderUrl.SetValue(area.Web.ThemedCssFolderUrl, resetThemeSubSitesCheckBox.Checked, FinishUrl, null);
			if (isInheriting)
			{
				UpdateCurrentComposedLookFromParentWeb(area.Web);
			}
		}
		else
		{
			ULS.SendTraceTag(1406997u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Web with URL {0} is a root web, so theme inheritance will remain disabled.", area.Url);
			area.ThemedCssFolderUrl.SetValue(area.Web.ThemedCssFolderUrl, resetThemeSubSitesCheckBox.Checked, FinishUrl, null);
		}
	}

	private static void UpdateCurrentComposedLookFromParentWeb(SPWeb web)
	{
		ULS.SendTraceTag(1406998u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Updating \"Current\" item in Composed Looks list");
		if (web.IsRootWeb || web.ParentWeb == null)
		{
			ULS.SendTraceTag(1406999u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Current web is either a root web or its parent web is null. \"Current\" item cannot be updated.");
			return;
		}
		SPList catalog = web.GetCatalog(SPListTemplateType.DesignCatalog);
		if (catalog == null)
		{
			ULS.SendTraceTag(1407000u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Could not find Composed Looks list on the current web. \"Current\" item cannot be updated.");
			return;
		}
		SPList catalog2 = web.ParentWeb.GetCatalog(SPListTemplateType.DesignCatalog);
		if (catalog2 == null)
		{
			ULS.SendTraceTag(1407001u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Could not find Composed Looks list on the parent web. \"Current\" item cannot be updated.");
			return;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 1u;
		sPQuery.Query = "<Where><Eq><FieldRef Name='DisplayOrder'/><Value Type='Number'>0</Value></Eq></Where>";
		sPQuery.ViewFields = "<FieldRef Name='DisplayOrder'/>";
		sPQuery.ViewFieldsOnly = true;
		SPListItemCollection items = catalog2.GetItems(sPQuery);
		if (items.Count == 0)
		{
			ULS.SendTraceTag(1407002u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Could not find \"Current\" item in parent web's Composed Looks list. \"Current\" item cannot be updated.");
			return;
		}
		SPListItem sPListItem = items[0];
		SPListItemCollection items2 = catalog.GetItems(sPQuery);
		SPListItem sPListItem2;
		if (items2.Count == 0)
		{
			sPListItem2 = catalog.AddItem();
			sPListItem2["Name"] = SPResource.GetString(CultureInfo.CurrentUICulture, "DesignGalleryCurrentItemName");
			sPListItem2["Title"] = SPResource.GetString(CultureInfo.CurrentUICulture, "DesignGalleryCurrentItemName");
			sPListItem2["DisplayOrder"] = 0;
		}
		else
		{
			sPListItem2 = items2[0];
		}
		sPListItem2["MasterPageUrl"] = sPListItem["MasterPageUrl"];
		sPListItem2["ThemeUrl"] = sPListItem["ThemeUrl"];
		sPListItem2["ImageUrl"] = sPListItem["ImageUrl"];
		sPListItem2["FontSchemeUrl"] = sPListItem["FontSchemeUrl"];
		sPListItem2.Update();
		ULS.SendTraceTag(1407003u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "\"Current\" item updated successfully.");
	}

	private void CreateChannelSpecificControls()
	{
		orderedDeviceChannels = from deviceChannel in deviceChannelDictionary.Values
			orderby deviceChannel.Priority descending, deviceChannel.CreatedDate
			select deviceChannel;
		if (orderedDeviceChannels.Count() > 0)
		{
			CreateChannelSpecificControlsForMasterPageSelection();
			ConfigureSystemMasterPageSelectionAndAlternateCssSelectionControls();
		}
	}

	private void CreateChannelSpecificControlsForMasterPageSelection()
	{
		Control parent = masterPageSelectionControl.Parent;
		parent.Controls.Remove(masterPageSelectionControl);
		bool flag = false;
		HtmlTable htmlTable = new HtmlTable();
		parent.Controls.Add(htmlTable);
		channelSpecificMasterPageSelectionControlDictionary = new Dictionary<int, DropDownListWithDetails>();
		foreach (DeviceChannel orderedDeviceChannel in orderedDeviceChannels)
		{
			if (orderedDeviceChannel.ID == 1)
			{
				AppendControlToHtmlTable(htmlTable, orderedDeviceChannel.Name, masterPageSelectionControl, disableControls: false);
				flag = true;
				continue;
			}
			bool flag2 = Microsoft.SharePoint.Publishing.Mobile.Utilities.IsmSPXFeatureEnabled(SPContext.Current.Web);
			DropDownListWithDetails dropDownListWithDetails = new DropDownListWithDetails();
			dropDownListWithDetails.ID = "masterPageSelectionControlFor" + orderedDeviceChannel.ID;
			dropDownListWithDetails.DropDownListId = "SiteMasterPageDropDownListFor" + orderedDeviceChannel.ID;
			dropDownListWithDetails.ShowImage = false;
			if (!flag2)
			{
				dropDownListWithDetails.ToolTip = masterPageSelectionControl.ToolTip;
			}
			AppendControlToHtmlTable(htmlTable, orderedDeviceChannel.Name, dropDownListWithDetails, flag2);
			channelSpecificMasterPageSelectionControlDictionary.Add(orderedDeviceChannel.ID, dropDownListWithDetails);
		}
		if (!flag)
		{
			AppendControlToHtmlTable(htmlTable, Resources.GetString(ResourceFileType.Templates, "defaultchannel_name"), masterPageSelectionControl, disableControls: false);
		}
	}

	private static void AppendControlToHtmlTable(HtmlTable ht, string name, Control childControl, bool disableControls)
	{
		HtmlTableRow htmlTableRow = new HtmlTableRow();
		ht.Controls.Add(htmlTableRow);
		HtmlTableCell htmlTableCell = new HtmlTableCell();
		htmlTableRow.Controls.Add(htmlTableCell);
		htmlTableCell.InnerText = name;
		htmlTableCell.Style.Add("min-width", "200px");
		htmlTableCell = new HtmlTableCell();
		htmlTableRow.Controls.Add(htmlTableCell);
		htmlTableCell.Style.Add("min-width", "200px");
		if (disableControls)
		{
			htmlTableRow.Disabled = true;
			htmlTableRow.Attributes.Add("class", "ms-selectorcontrol-alwaysdisabled");
		}
		htmlTableCell.Controls.Add(childControl);
	}

	private void ConfigureSystemMasterPageSelectionAndAlternateCssSelectionControls()
	{
		ConfigureSingleControlForAllChannels(systemMasterPageSelectionControl, systemMasterPageSelectionControl.Parent);
		ConfigureSingleControlForAllChannels(alternateCssSelector, alternateCssSelector.Parent);
	}

	private static void ConfigureSingleControlForAllChannels(Control targetControl, Control parentControl)
	{
		parentControl.Controls.Remove(targetControl);
		HtmlTable htmlTable = new HtmlTable();
		parentControl.Controls.Add(htmlTable);
		HtmlTableRow htmlTableRow = new HtmlTableRow();
		htmlTable.Controls.Add(htmlTableRow);
		HtmlTableCell htmlTableCell = new HtmlTableCell();
		htmlTableRow.Controls.Add(htmlTableCell);
		htmlTableCell.InnerText = Resources.GetString("MobileSettingsAllChannels");
		htmlTableCell.Style.Add("min-width", "200px");
		htmlTableCell = new HtmlTableCell();
		htmlTableRow.Controls.Add(htmlTableCell);
		htmlTableCell.Style.Add("min-width", "200px");
		htmlTableCell.Controls.Add(targetControl);
	}

	private void LoadValuesForChannelSpecificControls()
	{
		foreach (string key in deviceChannelDictionary.Keys)
		{
			DeviceChannel deviceChannel = deviceChannelDictionary[key];
			MasterPageMapping masterPageMapping = deviceChannel.GetMasterPageMapping(SPContext.Current.Web);
			if (deviceChannel.ID != DeviceChannel.DefaultChannelId)
			{
				DropDownListWithDetails dropDownListWithDetails = channelSpecificMasterPageSelectionControlDictionary[deviceChannel.ID];
				dropDownListWithDetails.DataList = dataListWithFollowDefaultChannel;
				if (!string.IsNullOrEmpty(masterPageMapping.MasterPageUrl) && !dropDownListWithDetails.SetSelectionByValue(masterPageMapping.MasterPageUrl))
				{
					invalidMasterUrlWarning.Visible = true;
				}
			}
		}
	}

	private void ApplyDirectChannelSpecificChanges(PublishingWeb area, out bool hasCustomMasterChangedForChannels)
	{
		MasterPageMappingsFile masterPageMappingsFile = new MasterPageMappingsFile(area.Web, isElevatedWeb: true);
		SetMappingsFileToInheritableProperties(area, masterPageMappingsFile);
		hasCustomMasterChangedForChannels = false;
		foreach (DeviceChannel value in deviceChannelDictionary.Values)
		{
			if (value.ID != DeviceChannel.DefaultChannelId && ApplyDirectChannelSpecificCustomMasterChange(masterPageMappingsFile, value))
			{
				hasCustomMasterChangedForChannels = true;
			}
		}
		if (hasCustomMasterChangedForChannels)
		{
			masterPageMappingsFile.Update();
		}
	}

	private static void SetMappingsFileToInheritableProperties(PublishingWeb area, MasterPageMappingsFile mappingsFile)
	{
		CustomMasterUrlProperty customMasterUrlProperty = area.CustomMasterUrl as CustomMasterUrlProperty;
		customMasterUrlProperty.MappingsFile = mappingsFile;
	}

	private bool ApplyDirectChannelSpecificCustomMasterChange(MasterPageMappingsFile mappingsFile, DeviceChannel deviceChannel)
	{
		bool result = false;
		if (channelSpecificMasterPageSelectionControlDictionary.TryGetValue(deviceChannel.ID, out var value))
		{
			string text = value.SelectedValue;
			if (string.CompareOrdinal(text, Resources.GetString("MobileSettingsFollowDefaultChannel")) == 0)
			{
				text = null;
			}
			if (!string.Equals(text, mappingsFile[deviceChannel.Alias].MasterPageUrl, StringComparison.OrdinalIgnoreCase))
			{
				result = true;
				mappingsFile[deviceChannel.Alias].MasterPageUrl = text;
			}
		}
		return result;
	}
}
