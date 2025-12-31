using System;
using System.Collections;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AddContentSourceControl : ManageContentSourceControl
{
	protected InputFormSectionHelpArea spSettingsHelpArea;

	protected InputFormSectionHelpText crawlSettingsInductiveText_main;

	protected InputFormSectionHelpText crawlSettingsInductiveText;

	protected InputFormDynamicSection sharepointSettings;

	protected InputFormDynamicSection webSettings;

	protected InputFormDynamicSection fileSettings;

	protected InputFormDynamicSection webPathDepthValidator;

	protected InputFormDynamicSection webServerHopsValidator;

	protected InputFormSectionHelpText startAddressSectionHelp;

	protected InputFormLabel sharepointSettingsLabel;

	protected InputFormLabel scheduleLabel;

	protected InputFormLabel contentSourceTypeLabel;

	protected InputFormRadioButton typeSharepointRadioButton;

	protected InputFormRadioButton typeWebRadioButton;

	protected InputFormRadioButton typeFileRadioButton;

	protected InputFormRadioButton typeExchangeRadioButton;

	protected InputFormRadioButton typeBdcRadioButton;

	protected InputFormRadioButton typeNotesRadioButton;

	protected InputFormRadioButton typeExternalRadioButton;

	protected InputFormSection externalConnectorSettingsSection;

	protected InputFormSectionFieldArea spSettingsFieldArea;

	protected InputFormSectionHelpText startCrawlRuleHelpText;

	private ContentSourceType ParseAddType()
	{
		ContentSourceType result = ContentSourceType.SharePoint;
		if (!base.IsPostBack)
		{
			string strA = base.Request.QueryString["addtype"];
			if (string.Compare(strA, ContentSourceType.SharePoint.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				typeSharepointRadioButton.Checked = true;
				result = ContentSourceType.SharePoint;
			}
			else if (string.Compare(strA, ContentSourceType.Web.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				typeWebRadioButton.Checked = true;
				result = ContentSourceType.Web;
			}
			else if (string.Compare(strA, ContentSourceType.File.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				typeFileRadioButton.Checked = true;
				result = ContentSourceType.File;
			}
			else if (string.Compare(strA, ContentSourceType.Exchange.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				typeExchangeRadioButton.Checked = true;
				result = ContentSourceType.Exchange;
			}
			else if (string.Compare(strA, ContentSourceType.Business.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				typeBdcRadioButton.Checked = true;
				result = ContentSourceType.Business;
			}
			else if (string.Compare(strA, ContentSourceType.LotusNotes.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				typeNotesRadioButton.Checked = true;
				result = ContentSourceType.LotusNotes;
			}
			else if (string.Compare(strA, ContentSourceType.CustomRepository.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				typeExternalRadioButton.Checked = true;
				result = ContentSourceType.CustomRepository;
			}
		}
		return result;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		bdcServiceApplicationProxiesDropDownList.SelectedIndexChanged += base.CreateBdcApplicationList;
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		nameTextBox.Focus();
		if (base.IsPostBack)
		{
			if (typeSharepointRadioButton.Checked)
			{
				typeSharepointRadioButton.Focus();
			}
			else if (typeWebRadioButton.Checked)
			{
				typeWebRadioButton.Focus();
			}
			else if (typeFileRadioButton.Checked)
			{
				typeFileRadioButton.Focus();
			}
			else if (typeExchangeRadioButton.Checked)
			{
				typeExchangeRadioButton.Focus();
			}
			else if (typeBdcRadioButton.Checked)
			{
				typeBdcRadioButton.Focus();
			}
			else if (typeNotesRadioButton.Checked)
			{
				typeNotesRadioButton.Focus();
			}
			else if (typeExternalRadioButton.Checked)
			{
				typeExternalRadioButton.Focus();
			}
		}
		webSettingsCrawlPageRadioButton.Attributes["onclick"] = "ClickRadioButton('" + webSettingsCrawlCustomRadioButton.ClientID + "')";
		webSettingsCrawlSiteRadioButton.Attributes["onclick"] = "ClickRadioButton('" + webSettingsCrawlCustomRadioButton.ClientID + "')";
		webSettingsCrawlCustomRadioButton.Attributes["onclick"] = "ClickRadioButton('" + webSettingsCrawlCustomRadioButton.ClientID + "')";
		bdcSettingsAllAppsRadioButton.Attributes["onclick"] = "ClickRadioButton('" + bdcSettingsSomeAppsRadioButton.ClientID + "')";
		bdcSettingsSomeAppsRadioButton.Attributes["onclick"] = "ClickRadioButton('" + bdcSettingsSomeAppsRadioButton.ClientID + "')";
		spContinuousCrawlRadioButton.Attributes["onclick"] = "ShowCrawlScheduleOptions('continuous')";
		spIncrementalCrawlRadioButton.Attributes["onclick"] = "ShowCrawlScheduleOptions('incremental')";
		ContentSourceType proposedContentType = ParseAddType();
		bool flag = true;
		spSettingsSection.Visible = true;
		spSettingsHelpArea.Visible = true;
		spSettingsFieldArea.Visible = true;
		startAddressSection.Visible = true;
		if (externalConnectorSettingsSection != null)
		{
			externalConnectorSettingsSection.Visible = false;
		}
		if (typeBdcRadioButton.Checked || typeExternalRadioButton.Checked)
		{
			if (typeExternalRadioButton.Checked)
			{
				startAddressSection.Visible = true;
				spSettingsHelpArea.Visible = false;
				spSettingsSection.Visible = false;
				spSettingsFieldArea.Visible = false;
				externalConnectorSettingsSection.Visible = true;
				externalConnectorText.Visible = false;
				CreateExternalConnectorList();
				if (externalConnectorAppList.Items.Count == 0)
				{
					externalConnectorError.IsValid = false;
					externalConnectorError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_CustomConnector_NoConnectorRegistered_Error);
				}
			}
			else if (typeBdcRadioButton.Checked)
			{
				startAddressSection.Visible = false;
				spSettingsHelpArea.Title = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcCrawlSettings_Text);
				bdcSettingsAllAppsRadioButton.Enabled = false;
				bdcSettingsAllAppsRadioButton.Checked = false;
				bdcSettingsSomeAppsRadioButton.Enabled = false;
				bdcSettingsSomeAppsRadioButton.Checked = false;
				CreateBdcServiceApplicationProxyList();
				if (bdcServiceApplicationProxiesDropDownList.Items.Count == 0)
				{
					bdcError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_NoBdcServiceApplicationProxies_Error);
					bdcError.IsValid = false;
					bdcServiceApplicationProxiesDropDownList.Enabled = false;
				}
				else
				{
					bool otherBdc = false;
					bool allApps = false;
					CheckBdcContentSources(out otherBdc, out allApps);
					if (allApps)
					{
						bdcError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcAllAppsWarning_Text);
					}
					else if (bdcSettingsAppList.Items.Count == 0)
					{
						bdcSettingsAllAppsRadioButton.Checked = false;
						bdcSettingsAllAppsRadioButton.Enabled = false;
						bdcAppText.Visible = true;
						bdcAppText.LabelText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcNoAppsWarning_Text);
					}
					else if (otherBdc)
					{
						bdcAppText.Visible = false;
						bdcAppText.LabelText = "";
						bdcSettingsSomeAppsRadioButton.Enabled = true;
						bdcSettingsSomeAppsRadioButton.Checked = true;
					}
					else
					{
						bdcAppText.Visible = false;
						bdcAppText.LabelText = "";
						bdcSettingsAllAppsRadioButton.Enabled = true;
						bdcSettingsAllAppsRadioButton.Checked = true;
						bdcSettingsSomeAppsRadioButton.Enabled = true;
					}
				}
			}
			else
			{
				spSettingsSection.Visible = false;
			}
			typeSharepointRadioButton.AutoPostBack = true;
			typeWebRadioButton.AutoPostBack = true;
			typeFileRadioButton.AutoPostBack = true;
			typeExchangeRadioButton.AutoPostBack = true;
			typeExternalRadioButton.AutoPostBack = true;
			typeNotesRadioButton.AutoPostBack = true;
			typeWebRadioButton.Attributes["onclick"] = "";
			typeSharepointRadioButton.Attributes["onclick"] = "";
			typeFileRadioButton.Attributes["onclick"] = "";
			typeExchangeRadioButton.Attributes["onclick"] = "";
			typeExternalRadioButton.Attributes["onclick"] = "";
			typeNotesRadioButton.Attributes["onclick"] = "";
			startAddressSection.Visible = typeExternalRadioButton.Checked;
		}
		else
		{
			spSettingsHelpArea.Title = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_CrawlSettings_Text);
			typeSharepointRadioButton.AutoPostBack = false;
			typeWebRadioButton.AutoPostBack = false;
			typeFileRadioButton.AutoPostBack = false;
			typeExchangeRadioButton.AutoPostBack = false;
			typeWebRadioButton.Attributes["onclick"] = "ChangeContentSourceType('web')";
			typeSharepointRadioButton.Attributes["onclick"] = "ChangeContentSourceType('sharepoint')";
			typeFileRadioButton.Attributes["onclick"] = "ChangeContentSourceType('file')";
			typeExchangeRadioButton.Attributes["onclick"] = "ChangeContentSourceType('exchange')";
			startAddressSection.Visible = true;
		}
		PopulatePriorityDropDown();
		priorityDropDown.LabelText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_PrioritySelect_Text);
		RegisterScripts();
		if (base.IsPostBack || !flag)
		{
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(base.SearchApp);
		if (content.ContentSources.Count >= ContentSourceCollection.Capacity)
		{
			typeSharepointRadioButton.Checked = true;
			typeSharepointRadioButton.Enabled = false;
			typeWebRadioButton.Checked = false;
			typeWebRadioButton.Enabled = false;
			typeFileRadioButton.Checked = false;
			typeFileRadioButton.Enabled = false;
			typeExchangeRadioButton.Checked = false;
			typeExchangeRadioButton.Enabled = false;
			typeBdcRadioButton.Checked = false;
			typeBdcRadioButton.Enabled = false;
			typeNotesRadioButton.Checked = false;
			typeNotesRadioButton.Enabled = false;
			typeExternalRadioButton.Checked = false;
			typeExternalRadioButton.Enabled = false;
			nameTextBox.Enabled = false;
			contentSourceTypeLabel.Enabled = false;
			startAddressesTextBox.Enabled = false;
			sharepointSettingsLabel.Enabled = false;
			spSettingsCrawlAllRadioButton.Enabled = false;
			spSettingsCrawlSiteRadioButton.Enabled = false;
			spContinuousCrawlRadioButton.Enabled = false;
			spIncrementalCrawlRadioButton.Enabled = false;
			scheduleLabel.Enabled = false;
			scheduleFullDropDown.Enabled = false;
			scheduleIncDropDown.Enabled = false;
			fullCrawlLink.Enabled = false;
			incCrawlLink.Enabled = false;
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_ContentSourceCapacityReached_Error);
			pageLevelError.ErrorText = string.Format(CultureInfo.CurrentCulture, format, new object[1] { ContentSourceCollection.Capacity });
			return;
		}
		if (SearchService.Service.SearchApplications.IsEmpty || !content.LotusNotesConfigured)
		{
			typeNotesRadioButton.Visible = false;
		}
		Hashtable hashtable = new Hashtable();
		ArrayList arrayList = new ArrayList();
		foreach (ContentSource contentSource in content.ContentSources)
		{
			if (contentSource.IncrementalCrawlSchedule != null)
			{
				string description = contentSource.IncrementalCrawlSchedule.Description;
				if (!hashtable.Contains(description))
				{
					hashtable.Add(description, null);
					arrayList.Add(contentSource.IncrementalCrawlSchedule);
				}
			}
			if (contentSource.FullCrawlSchedule != null)
			{
				string description = contentSource.FullCrawlSchedule.Description;
				if (!hashtable.Contains(description))
				{
					hashtable.Add(description, null);
					arrayList.Add(contentSource.FullCrawlSchedule);
				}
			}
		}
		string item = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_NoSchedule_Text);
		scheduleFullDropDown.Items.Add(item);
		scheduleIncDropDown.Items.Add(item);
		if (arrayList.Count > 0)
		{
			for (int i = 0; i < arrayList.Count; i++)
			{
				string description2 = ((Schedule)arrayList[i]).Description;
				scheduleFullDropDown.Items.Add(description2);
				scheduleIncDropDown.Items.Add(description2);
			}
		}
		spSettingsCrawlAllRadioButton.Checked = true;
		webSettingsCrawlPageRadioButton.Checked = true;
		fileSettingsCrawlAllRadioButton.Checked = true;
		spIncrementalCrawlRadioButton.Checked = true;
		ParseUrlParameters(proposedContentType);
	}

	private void ParseUrlParameters(ContentSourceType proposedContentType)
	{
		if (base.IsPostBack)
		{
			return;
		}
		string text = base.Request.QueryString["addname"];
		if (!string.IsNullOrEmpty(text))
		{
			nameTextBox.Text = text;
		}
		string[] values = base.Request.QueryString.GetValues("addsd");
		if (values != null && values.Length > 0)
		{
			FillStartAddressBox(values);
		}
		switch (proposedContentType)
		{
		case ContentSourceType.SharePoint:
		{
			string strA = base.Request.QueryString["addspbehavior"];
			if (string.Compare(strA, SharePointCrawlBehavior.CrawlSites.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				PopulateSharePointCrawlBehaviorRadioButtons(SharePointCrawlBehavior.CrawlSites);
			}
			else if (string.Compare(strA, SharePointCrawlBehavior.CrawlVirtualServers.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				PopulateSharePointCrawlBehaviorRadioButtons(SharePointCrawlBehavior.CrawlVirtualServers);
			}
			break;
		}
		case ContentSourceType.Web:
		{
			int result2 = int.MaxValue;
			int result3 = 0;
			if (!int.TryParse(base.Request.QueryString["maxpageenumdepth"], out result2))
			{
				result2 = int.MaxValue;
			}
			if (!int.TryParse(base.Request.QueryString["maxsiteenumdepth"], out result3))
			{
				result3 = 0;
			}
			PopulateWebContentSettings(result2, result3);
			break;
		}
		case ContentSourceType.File:
		{
			bool result5 = true;
			if (!bool.TryParse(base.Request.QueryString["followdir"], out result5))
			{
				result5 = true;
			}
			PopulateFollowDicotriesRadioButtons(result5);
			break;
		}
		case ContentSourceType.Exchange:
		{
			bool result4 = true;
			if (!bool.TryParse(base.Request.QueryString["followdir"], out result4))
			{
				result4 = true;
			}
			PopulateFollowDicotriesRadioButtons(result4);
			break;
		}
		case ContentSourceType.Business:
		{
			bool result = true;
			if (!bool.TryParse(base.Request.QueryString["allbdcapps"], out result))
			{
				result = true;
			}
			if (result && bdcSettingsAllAppsRadioButton.Enabled)
			{
				bdcSettingsAllAppsRadioButton.Checked = true;
			}
			break;
		}
		default:
			_ = 6;
			break;
		}
	}

	public void Commit()
	{
		if (!Page.IsValid)
		{
			return;
		}
		ContentSource contentSource = null;
		bool flag = true;
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(base.SearchApp);
		try
		{
			if (typeSharepointRadioButton.Checked)
			{
				SharePointCrawlBehavior wssCrawlStyle = SharePointCrawlBehavior.CrawlVirtualServers;
				if (spSettingsCrawlSiteRadioButton.Checked)
				{
					wssCrawlStyle = SharePointCrawlBehavior.CrawlSites;
				}
				contentSource = content.ContentSources.Create(typeof(SharePointContentSource), wssCrawlStyle, nameTextBox.Text);
				flag = MakeSharepointContentSource((SharePointContentSource)contentSource);
			}
			else if (typeWebRadioButton.Checked)
			{
				contentSource = content.ContentSources.Create(typeof(WebContentSource), nameTextBox.Text);
				flag = MakeWebsiteContentSource((WebContentSource)contentSource);
			}
			else if (typeFileRadioButton.Checked)
			{
				contentSource = content.ContentSources.Create(typeof(FileShareContentSource), nameTextBox.Text);
				flag = MakeHierarchicalContentSource((FileShareContentSource)contentSource);
			}
			else if (typeExchangeRadioButton.Checked)
			{
				contentSource = content.ContentSources.Create(typeof(ExchangePublicFolderContentSource), nameTextBox.Text);
				flag = MakeExchangeContentSource((ExchangePublicFolderContentSource)contentSource);
			}
			else if (typeBdcRadioButton.Checked)
			{
				contentSource = content.ContentSources.Create(typeof(BusinessDataContentSource), nameTextBox.Text);
				flag = MakeBdcContentSource((BusinessDataContentSource)contentSource);
			}
			else if (typeNotesRadioButton.Checked)
			{
				contentSource = content.ContentSources.Create(typeof(LotusNotesContentSource), nameTextBox.Text);
				flag = MakeHierarchicalContentSource((LotusNotesContentSource)contentSource);
			}
			else
			{
				if (!typeExternalRadioButton.Checked)
				{
					return;
				}
				contentSource = content.ContentSources.Create(typeof(CustomConnectorContentSource), nameTextBox.Text);
				flag = MakeExternalConnectorContentSource((CustomConnectorContentSource)contentSource);
			}
		}
		catch (ArgumentException)
		{
			contentSourceNameError.IsValid = false;
			contentSourceNameError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_DuplicateName_Error);
			return;
		}
		catch (COMException ex2)
		{
			contentSourceNameError.IsValid = false;
			contentSourceNameError.ErrorMessage = ex2.Message;
			flag = false;
		}
		if (!flag)
		{
			int id = contentSource.Id;
			content = new Microsoft.Office.Server.Search.Administration.Content(base.SearchApp);
			contentSource = content.ContentSources[id];
			contentSource.Delete();
		}
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<script language='javascript'>");
		stringBuilder.Append("\r\n                    function OnLoad()\r\n                    {\r\n                        OnBaseLoad();\r\n                      if (document.getElementById('");
		stringBuilder.Append(webSettingsCrawlCustomRadioButton.ClientID);
		stringBuilder.Append("') != null) \r\n                \r\n                      {\r\n                        document.getElementById('");
		stringBuilder.Append(webSettingsCrawlCustomRadioButton.ClientID);
		stringBuilder.Append("').checkboxBindings = \r\n                            ['");
		stringBuilder.Append(webSettingsPageDepthCheckBox.ClientID);
		stringBuilder.Append("', '");
		stringBuilder.Append(webSettingsServerHopsCheckBox.ClientID);
		stringBuilder.Append("'];\r\n                      }\r\n\r\n                      if (document.getElementById('");
		stringBuilder.Append(bdcSettingsSomeAppsRadioButton.ClientID);
		stringBuilder.Append("') != null) \r\n                      {\r\n                        document.getElementById('");
		stringBuilder.Append(bdcSettingsSomeAppsRadioButton.ClientID);
		stringBuilder.Append("').checkboxBindings = \r\n                            [");
		for (int i = 0; i < bdcSettingsAppList.Items.Count; i++)
		{
			if (i > 0)
			{
				stringBuilder.Append(", ");
			}
			stringBuilder.Append("'");
			stringBuilder.Append(bdcSettingsAppList.ClientID);
			stringBuilder.Append("_");
			stringBuilder.Append(i.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("'");
		}
		stringBuilder.Append("];\r\n                      }\r\n                      if (document.getElementById('");
		stringBuilder.Append(webSettingsPageDepthCheckBox.ClientID);
		stringBuilder.Append("') != null) \r\n                      {\r\n                        document.getElementById('");
		stringBuilder.Append(webSettingsPageDepthCheckBox.ClientID);
		stringBuilder.Append("').textboxBinding = '");
		stringBuilder.Append(webSettingsPageDepthTextBox.ClientID);
		stringBuilder.Append("';\r\n                      }\r\n                      if (document.getElementById('");
		stringBuilder.Append(webSettingsServerHopsCheckBox.ClientID);
		stringBuilder.Append("') != null) \r\n                      {\r\n                        document.getElementById('");
		stringBuilder.Append(webSettingsServerHopsCheckBox.ClientID);
		stringBuilder.Append("').textboxBinding = '");
		stringBuilder.Append(webSettingsServerHopsTextBox.ClientID);
		stringBuilder.Append("'; } ");
		stringBuilder.Append("            \r\n                        // reset all the radiobuttons w/ bound controls\r\n                        ClickRadioButton('");
		stringBuilder.Append(webSettingsCrawlCustomRadioButton.ClientID);
		stringBuilder.Append("', true);\r\n                        ClickRadioButton('");
		stringBuilder.Append(bdcSettingsSomeAppsRadioButton.ClientID);
		stringBuilder.Append("', true);\r\n                        \r\n                        // show the correct section\r\n                        ChangeContentSourceType('');\r\n                        \r\n                        // initialize the schedule stuff\r\n                        InitializeDropdown('");
		stringBuilder.Append(scheduleFullDropDown.ClientID);
		stringBuilder.Append("', 'full');\r\n                        InitializeDropdown('");
		stringBuilder.Append(scheduleIncDropDown.ClientID);
		stringBuilder.Append("', 'inc');\r\n                        ChangeScheduleDropDown(document.getElementById('");
		stringBuilder.Append(scheduleFullDropDown.ClientID);
		stringBuilder.Append("'), 'full');\r\n                        ChangeScheduleDropDown(document.getElementById('");
		stringBuilder.Append(scheduleIncDropDown.ClientID);
		stringBuilder.Append("'), 'inc');\r\n                    }\r\n\r\n                    // append an onload event handler\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    { \r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnLoad');\r\n                    ");
		stringBuilder.Append("\r\n                    function ChangeContentSourceType(type)\r\n                    {\r\n                        // if the section name doesn't exist, figure it out\r\n                        if(type == '')\r\n                        {\r\n                            if(document.getElementById('");
		stringBuilder.Append(typeSharepointRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                            {\r\n                                type = 'sharepoint';\r\n                            }\r\n                            else if(document.getElementById('");
		stringBuilder.Append(typeWebRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                            {\r\n                                type = 'web';\r\n                            }\r\n                            else if(document.getElementById('");
		stringBuilder.Append(typeFileRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                            {\r\n                                type = 'file';\r\n                            }\r\n                            else if(document.getElementById('");
		stringBuilder.Append(typeExchangeRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                            {\r\n                                type = 'exchange';\r\n                            }\r\n                            else if(document.getElementById('");
		stringBuilder.Append(typeBdcRadioButton.ClientID);
		stringBuilder.Append("') && document.getElementById('");
		stringBuilder.Append(typeBdcRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                            {\r\n                                type = 'bdc';\r\n                            }\r\n                            else if(document.getElementById('");
		stringBuilder.Append(typeNotesRadioButton.ClientID);
		stringBuilder.Append("') && document.getElementById('");
		stringBuilder.Append(typeNotesRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                            {\r\n                                type = 'notes';\r\n                            }\r\n                            else if(document.getElementById('");
		stringBuilder.Append(typeExternalRadioButton.ClientID);
		stringBuilder.Append("') && document.getElementById('");
		stringBuilder.Append(typeExternalRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                            {\r\n                                type = 'external';\r\n                            }\r\n                        }\r\n                        else\r\n                        {\r\n                            // reset all the settings controls\r\n                            ResetSettings();\r\n                        }\r\n                        \r\n                        if(type == 'sharepoint')\r\n                        {\r\n                            document.getElementById('crawlSettingsInductiveText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_SharepointSettingsHelp_Text)));
		stringBuilder.Append("<br/><br/>");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_SharepointSettingsCautionHelp_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressesExampleLabel'))\r\n                                document.getElementById('startAddressesExampleLabel').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SharepointURL_AddressExample_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressSectionHelp'))\r\n                                document.getElementById('startAddressSectionHelp').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_SpStartAddressesHelp_Text)));
		stringBuilder.Append("';\r\n                            ShowPageSection('sharepointSettings');\r\n                        }\r\n                        else if(type == 'web')\r\n                        {\r\n                            document.getElementById('crawlSettingsInductiveText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_WebSettingsHelp_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressesExampleLabel'))\r\n                                document.getElementById('startAddressesExampleLabel').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.WebURL_AddressExample_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressSectionHelp'))\r\n                                document.getElementById('startAddressSectionHelp').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_WebStartAddressesHelp_Text)));
		stringBuilder.Append("';\r\n                            ShowPageSection('webSettings');\r\n                        }\r\n                        else if(type == 'file')\r\n                        {\r\n                            document.getElementById('crawlSettingsInductiveText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_FileSettingsHelp_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressesExampleLabel'))\r\n                                document.getElementById('startAddressesExampleLabel').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.FileURL_AddressExample_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressSectionHelp'))\r\n                                document.getElementById('startAddressSectionHelp').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_FileStartAddressesHelp_Text)));
		stringBuilder.Append("';\r\n                            ShowPageSection('fileSettings');\r\n                        }\r\n                        else if(type == 'exchange')\r\n                        {\r\n                            document.getElementById('crawlSettingsInductiveText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_FileSettingsHelp_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressesExampleLabel'))\r\n                                document.getElementById('startAddressesExampleLabel').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Exch2kURL_AddressExample_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressSectionHelp'))\r\n                                document.getElementById('startAddressSectionHelp').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_ExchStartAddressesHelp_Text)));
		stringBuilder.Append("';\r\n                            ShowPageSection('fileSettings');\r\n                        }\r\n                        else if(type == 'bdc')\r\n                        {\r\n                            document.getElementById('crawlSettingsInductiveText_main').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcSettingsMainHelp_Text)));
		stringBuilder.Append("';\r\n                            document.getElementById('crawlSettingsInductiveText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcSettingsHelp_Text)));
		stringBuilder.Append("';\r\n                            ShowPageSection('bdcSettings');\r\n                        }\r\n                        else if(type == 'notes')\r\n                        {\r\n                            document.getElementById('crawlSettingsInductiveText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_FileSettingsHelp_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressesExampleLabel'))\r\n                                document.getElementById('startAddressesExampleLabel').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.LotusNotesURL_AddressExample_Text)));
		stringBuilder.Append("';\r\n                            if(document.getElementById('startAddressSectionHelp'))\r\n                                document.getElementById('startAddressSectionHelp').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_LotusNotesStartAddressesHelp_Text)));
		stringBuilder.Append("';\r\n                            ShowPageSection('fileSettings');\r\n                        }\r\n                        else if(type == 'external')\r\n                        {\r\n                            //do nothing\r\n                        }\r\n                        else\r\n                        {\r\n                            alert('ChangeContentSourceType - Invalid content source type!');\r\n                        }\r\n                    }");
		stringBuilder.Append("\r\n                    function ShowPageSection(sectionName)\r\n                    {   \r\n                        if (document.getElementById('sharepointSettings') == null )\r\n                            return;\r\n                        \r\n                        // hide all the sections\r\n                        document.getElementById('sharepointSettings').style.display = 'none';\r\n                        document.getElementById('webSettings').style.display = 'none';\r\n                        document.getElementById('fileSettings').style.display = 'none';\r\n                        document.getElementById('bdcSettings').style.display = 'none';\r\n                        // show the section in question\r\n                        document.getElementById(sectionName).style.display = 'block';\r\n\r\n                        ShowCrawlOptions(sectionName);\r\n                    }\r\n\r\n                    function ShowCrawlOptions(sectionName)\r\n                    {\r\n                        if (document.getElementById('sharepointSettings') == null )\r\n                            return;\r\n                    var continuousCrawlHelpText = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_ContinuousCrawlScheduleHelp_Text)));
		stringBuilder.Append("';\r\n\r\n                        if(sectionName == 'sharepointSettings')\r\n                        {\r\n                            document.getElementById('spCrawlScheduleOptions').style.display = 'block';\r\n                            document.getElementById('continuousCrawlScheduleHelp').innerHTML = continuousCrawlHelpText;\r\n                        }\r\n                        else\r\n                        {\r\n                            document.getElementById('spCrawlScheduleOptions').style.display = 'none';\r\n                            document.getElementById('continuousCrawlScheduleHelp').innerHTML = '';\r\n                        }\r\n                    }\r\n\r\n                    function HideAllSettingsSection(sectionName)\r\n                    {   \r\n                        if (document.getElementById('sharepointSettings') == null )\r\n                            return;\r\n                            \r\n                        // hide all the sections\r\n                        document.getElementById('sharepointSettings').style.display = 'none';\r\n                        document.getElementById('webSettings').style.display = 'none';\r\n                        document.getElementById('fileSettings').style.display = 'none';\r\n                        document.getElementById('bdcSettings').style.display = 'none';\r\n                        document.getElementById('crawlSettingsInductiveText').innerHTML = '';\r\n                        document.getElementById('startAddressSectionHelp').innerHTML = '';\r\n                        document.getElementById('crawlSettingsInductiveText_main').innerHTML = '';\r\n                    }");
		stringBuilder.Append("\r\n                    function ResetSettings()\r\n                    {       \r\n                        if (null == document.getElementById('");
		stringBuilder.Append(spSettingsCrawlAllRadioButton.ClientID);
		stringBuilder.Append("'))\r\n                            return;\r\n                    \r\n                        // reset the radio buttons\r\n                        document.getElementById('");
		stringBuilder.Append(spSettingsCrawlAllRadioButton.ClientID);
		stringBuilder.Append("').checked = true;\r\n                        document.getElementById('");
		stringBuilder.Append(webSettingsCrawlSiteRadioButton.ClientID);
		stringBuilder.Append("').checked = true;\r\n                        document.getElementById('");
		stringBuilder.Append(fileSettingsCrawlAllRadioButton.ClientID);
		stringBuilder.Append("').checked = true;\r\n                        document.getElementById('");
		stringBuilder.Append(bdcSettingsAllAppsRadioButton.ClientID);
		stringBuilder.Append("').checked = true;\r\n                        \r\n                        // reset all the radiobuttons w/ bound controls\r\n                        ClickRadioButton('");
		stringBuilder.Append(webSettingsCrawlCustomRadioButton.ClientID);
		stringBuilder.Append("');\r\n                        \r\n                        // hide the error messages\r\n                        HideSettingsValidators();\r\n                    }");
		stringBuilder.Append("\r\n                    function HideSettingsValidators()\r\n                    {                        \r\n                        if (null == document.getElementById('webPathDepthValidator'))\r\n                            return;\r\n                            \r\n                        document.getElementById('webPathDepthValidator').style.display = 'none';\r\n                        document.getElementById('webServerHopsValidator').style.display = 'none';\r\n                    }\r\n                </script>\r\n            ");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__AddContentSourceScripts__", stringBuilder.ToString());
		RegisterBaseScripts();
	}

	protected void WebPageDepthValidation(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (!typeWebRadioButton.Checked || !webSettingsCrawlCustomRadioButton.Checked || !webSettingsPageDepthCheckBox.Checked)
		{
			return;
		}
		if (string.IsNullOrEmpty(webSettingsPageDepthTextBox.Text))
		{
			args.IsValid = false;
			return;
		}
		int result = 0;
		if (webSettingsPageDepthTextBox.Text.Length > 10)
		{
			args.IsValid = false;
		}
		else if (!int.TryParse(webSettingsPageDepthTextBox.Text, out result) || result < 0 || result >= int.MaxValue)
		{
			args.IsValid = false;
		}
	}

	protected void WebServerHopsValidation(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (!typeWebRadioButton.Checked || !webSettingsCrawlCustomRadioButton.Checked || !webSettingsServerHopsCheckBox.Checked)
		{
			return;
		}
		if (string.IsNullOrEmpty(webSettingsServerHopsTextBox.Text))
		{
			args.IsValid = false;
			return;
		}
		int result = 0;
		if (webSettingsServerHopsTextBox.Text.Length > 10)
		{
			args.IsValid = false;
		}
		else if (!int.TryParse(webSettingsServerHopsTextBox.Text, out result) || result < 0 || result >= int.MaxValue)
		{
			args.IsValid = false;
		}
	}
}
