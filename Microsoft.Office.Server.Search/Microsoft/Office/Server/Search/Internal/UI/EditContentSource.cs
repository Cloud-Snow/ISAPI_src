using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditContentSource : ManageContentSource
{
	private const string ReturnSelectionPage = "ReturnSelectionPage";

	protected LabelLoc typeDetailsLabel;

	protected LabelLoc statusDetailsLabel;

	protected LabelLoc continuousCrawlStatusLabel;

	protected LabelLoc lastCrawlTypeLabel;

	protected LabelLoc lastCrawlBeganLabel;

	protected LabelLoc lastCrawlCompletedLabel;

	protected LabelLoc lastCrawlDurationLabel;

	protected HyperLink ViewCrawlHistoryLink;

	protected InputFormLabel startAddressesExampleLabel;

	protected InputFormCustomValidator valStartAddresses;

	protected InputFormSection spSettingsSection;

	protected InputFormSection webSettingsSection;

	protected InputFormSection fileSettingsSection;

	protected InputFormSection o12BdcSettingsSection;

	protected InputFormSection bdcSettingsSection;

	protected InputFormSection externalConnectorSettingsSection;

	protected InputFormDynamicSection spCrawlScheduleOptions;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		bdcServiceApplicationProxiesDropDownList.SelectedIndexChanged += base.CreateBdcApplicationList;
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_PageTitle_Text)), new object[1] { base.CurrentSearchApplication.Name }));
		pageTitle.Text = text;
		pageHeader.Text = text;
		webSettingsCrawlPageRadioButton.Attributes["onclick"] = "ClickRadioButton('" + webSettingsCrawlCustomRadioButton.ClientID + "')";
		webSettingsCrawlSiteRadioButton.Attributes["onclick"] = "ClickRadioButton('" + webSettingsCrawlCustomRadioButton.ClientID + "')";
		webSettingsCrawlCustomRadioButton.Attributes["onclick"] = "ClickRadioButton('" + webSettingsCrawlCustomRadioButton.ClientID + "')";
		bdcSettingsAllAppsRadioButton.Attributes["onclick"] = "ClickRadioButton('" + bdcSettingsSomeAppsRadioButton.ClientID + "')";
		bdcSettingsSomeAppsRadioButton.Attributes["onclick"] = "ClickRadioButton('" + bdcSettingsSomeAppsRadioButton.ClientID + "')";
		RegisterScripts();
		int id;
		try
		{
			id = int.Parse(base.Request.QueryString["cid"], NumberFormatInfo.CurrentInfo);
		}
		catch
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_InvalidContentSourceId_Error);
			pageLevelError.EncodedErrorText = string.Format(CultureInfo.CurrentCulture, format, new object[1] { FormatPageUrlWithSSAId("listcontentsources.aspx") });
			DisableAllControls();
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(base.CurrentSearchApplication);
		ContentSource contentSource = null;
		try
		{
			contentSource = content.ContentSources[id];
		}
		catch (UpdatedConcurrencyException)
		{
			content = new Microsoft.Office.Server.Search.Administration.Content(base.CurrentSearchApplication);
			try
			{
				contentSource = content.ContentSources[id];
			}
			catch
			{
				string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_InvalidContentSourceId_Error);
				pageLevelError.EncodedErrorText = string.Format(CultureInfo.CurrentCulture, format2, new object[1] { FormatPageUrlWithSSAId("listcontentsources.aspx") });
				DisableAllControls();
				return;
			}
		}
		catch
		{
			string format3 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_InvalidContentSourceId_Error);
			pageLevelError.EncodedErrorText = string.Format(CultureInfo.CurrentCulture, format3, new object[1] { FormatPageUrlWithSSAId("listcontentsources.aspx") });
			DisableAllControls();
			return;
		}
		PopulatePriorityDropDown(contentSource);
		priorityDropDown.LabelText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_PrioritySelect_Text);
		if (base.IsPostBack && !(contentSource is BusinessDataContentSource))
		{
			return;
		}
		continuousCrawlScheduleHelp.Visible = false;
		scheduleIncDropDown.Visible = true;
		string text2 = "";
		if (contentSource is SharePointContentSource)
		{
			spSettingsSection.Visible = true;
			spCrawlScheduleOptions.Visible = true;
			continuousCrawlScheduleHelp.Visible = true;
			startAddressesExampleLabel.IndentedText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SharepointURL_AddressExample_Text);
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSource_TypeSharepoint_Text);
			SharePointContentSource sharePointContentSource = contentSource as SharePointContentSource;
			PopulateSharePointCrawlBehaviorRadioButtons(sharePointContentSource.SharePointCrawlBehavior);
			spSettingsCrawlSiteRadioButton.Enabled = false;
			spSettingsCrawlAllRadioButton.Enabled = false;
			PopulateContinuousCrawlSettings(sharePointContentSource.EnableContinuousCrawls);
		}
		else if (contentSource is WebContentSource)
		{
			webSettingsSection.Visible = true;
			startAddressesExampleLabel.IndentedText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.WebURL_AddressExample_Text);
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSource_TypeWebSite_Text);
			WebContentSource webContentSource = contentSource as WebContentSource;
			PopulateWebContentSettings(webContentSource.MaxPageEnumerationDepth, webContentSource.MaxSiteEnumerationDepth);
		}
		else if (contentSource is FileShareContentSource)
		{
			fileSettingsSection.Visible = true;
			startAddressesExampleLabel.IndentedText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.FileURL_AddressExample_Text);
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSource_TypeFileShare_Text);
			FileShareContentSource fileShareContentSource = contentSource as FileShareContentSource;
			PopulateFollowDicotriesRadioButtons(fileShareContentSource.FollowDirectories);
		}
		else if (contentSource is ExchangePublicFolderContentSource)
		{
			fileSettingsSection.Visible = true;
			startAddressesExampleLabel.IndentedText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Exch2kURL_AddressExample_Text);
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSource_TypeExchange_Text);
			ExchangePublicFolderContentSource exchangePublicFolderContentSource = contentSource as ExchangePublicFolderContentSource;
			PopulateFollowDicotriesRadioButtons(exchangePublicFolderContentSource.FollowDirectories);
			int num = 0;
			string[] array = new string[contentSource.StartAddresses.Count];
			foreach (Uri startAddress3 in contentSource.StartAddresses)
			{
				array[num++] = ExchangePublicFolderContentSource.GetOriginalExchangeStartAddress(startAddress3);
			}
			FillStartAddressBox(array);
		}
		else if (contentSource is LotusNotesContentSource)
		{
			fileSettingsSection.Visible = true;
			startAddressesExampleLabel.IndentedText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.LotusNotesURL_AddressExample_Text);
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSource_TypeLotusNotes_Text);
			LotusNotesContentSource lotusNotesContentSource = contentSource as LotusNotesContentSource;
			PopulateFollowDicotriesRadioButtons(lotusNotesContentSource.FollowDirectories);
		}
		else if (contentSource is O12BusinessDataContentSource)
		{
			o12BdcSettingsSection.Visible = true;
			try
			{
				CreateO12BdcApplicationList(contentSource);
				o12BdcSettingsAllAppsRadioButton.Enabled = false;
				o12BdcSettingsSomeAppsRadioButton.Enabled = false;
				o12BdcSettingsAllAppsRadioButton.Checked = false;
				o12BdcSettingsSomeAppsRadioButton.Checked = false;
				bool flag = false;
				Hashtable hashtable = new Hashtable();
				string text3 = string.Empty;
				foreach (Uri startAddress4 in contentSource.StartAddresses)
				{
					string searchAppName = string.Empty;
					string bdcAppName = string.Empty;
					_ = Guid.Empty;
					O12BusinessDataContentSource.ParseStartAddress(startAddress4, out searchAppName, out bdcAppName);
					if (string.IsNullOrEmpty(text3))
					{
						text3 = searchAppName;
					}
					else if (!string.Equals(text3, searchAppName, StringComparison.OrdinalIgnoreCase))
					{
						continue;
					}
					if (string.IsNullOrEmpty(bdcAppName))
					{
						o12BdcSettingsAllAppsRadioButton.Checked = true;
						o12BdcSettingsAllAppsRadioButton.Enabled = true;
						foreach (ListItem item2 in o12BdcSettingsAppList.Items)
						{
							item2.Enabled = false;
						}
						flag = true;
						break;
					}
					hashtable.Add(bdcAppName, bdcAppName);
				}
				if (!flag)
				{
					o12BdcSettingsSomeAppsRadioButton.Checked = true;
					o12BdcSettingsSomeAppsRadioButton.Enabled = true;
					if (o12BdcSettingsAppList.Items.Count > 0)
					{
						int num2 = 0;
						foreach (ListItem item3 in o12BdcSettingsAppList.Items)
						{
							if (hashtable.Contains(SPHttpUtility.HtmlDecode(item3.Value)))
							{
								item3.Selected = true;
								num2++;
								if (num2 >= hashtable.Count)
								{
									break;
								}
							}
						}
					}
					else
					{
						o12BdcAppText.Visible = true;
						o12BdcAppText.LabelText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcNoAppsWarning_Text);
					}
				}
			}
			catch (Exception ex2)
			{
				o12BdcError.ErrorMessage = ex2.Message;
				o12BdcError.IsValid = false;
			}
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSource_TypeBdc_Text);
			startAddressSection.Visible = false;
		}
		else if (contentSource is BusinessDataContentSource)
		{
			bdcSettingsSection.Visible = true;
			try
			{
				CreateBdcServiceApplicationProxyList();
				bdcServiceApplicationProxiesDropDownList.Enabled = true;
				bdcSettingsAllAppsRadioButton.Enabled = false;
				bdcSettingsSomeAppsRadioButton.Enabled = false;
				bdcSettingsAllAppsRadioButton.Checked = false;
				bdcSettingsSomeAppsRadioButton.Checked = false;
				bool flag2 = false;
				Hashtable hashtable2 = new Hashtable();
				ArrayList arrayList = new ArrayList();
				string text4 = string.Empty;
				foreach (Uri startAddress5 in contentSource.StartAddresses)
				{
					string bdcAppName2 = string.Empty;
					string lobSystemName = string.Empty;
					string lobSystemInstanceName = string.Empty;
					Guid partitionId = Guid.Empty;
					try
					{
						BusinessDataContentSource.ParseStartAddress(startAddress5, out bdcAppName2, out lobSystemName, out lobSystemInstanceName, out partitionId);
						if (string.IsNullOrEmpty(text4))
						{
							text4 = bdcAppName2;
							if (!base.IsPostBack && !string.Equals(bdcServiceApplicationProxiesDropDownList.SelectedItem.Value, text4, StringComparison.Ordinal))
							{
								for (int i = 0; i < bdcServiceApplicationProxiesDropDownList.Items.Count; i++)
								{
									ListItem listItem3 = bdcServiceApplicationProxiesDropDownList.Items[i];
									if (string.Equals(listItem3.Value, text4, StringComparison.Ordinal))
									{
										bdcServiceApplicationProxiesDropDownList.SelectedIndex = i;
										CreateBdcApplicationList(this, null);
										break;
									}
								}
							}
						}
					}
					catch (MetadataObjectNotFoundException)
					{
						arrayList.Add(startAddress5);
						continue;
					}
					if (string.IsNullOrEmpty(lobSystemInstanceName))
					{
						bdcSettingsAllAppsRadioButton.Checked = true;
						bdcSettingsAllAppsRadioButton.Enabled = true;
						foreach (ListItem item4 in bdcSettingsAppList.Items)
						{
							item4.Enabled = false;
						}
						flag2 = true;
						break;
					}
					hashtable2.Add(startAddress5.OriginalString.ToLowerInvariant(), lobSystemInstanceName);
				}
				if (!flag2)
				{
					bdcSettingsSomeAppsRadioButton.Checked = true;
					bdcSettingsSomeAppsRadioButton.Enabled = true;
					if (bdcSettingsAppList.Items.Count > 0)
					{
						int num3 = 0;
						foreach (ListItem item5 in bdcSettingsAppList.Items)
						{
							if (hashtable2.Contains(SPHttpUtility.HtmlDecode(item5.Value).ToLowerInvariant()))
							{
								item5.Selected = true;
								num3++;
								if (num3 >= hashtable2.Count)
								{
									break;
								}
							}
						}
					}
					else
					{
						bdcAppText.Visible = true;
						bdcAppText.LabelText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcNoAppsWarning_Text);
					}
				}
				foreach (Uri item6 in arrayList)
				{
					contentSource.StartAddresses.Remove(item6);
				}
			}
			catch (Exception ex4)
			{
				bdcError.ErrorMessage = ex4.Message;
				bdcError.IsValid = false;
				bdcServiceApplicationProxiesDropDownList.Enabled = false;
			}
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSource_TypeBdc_Text);
			startAddressSection.Visible = false;
		}
		else
		{
			if (!(contentSource is CustomConnectorContentSource))
			{
				if (contentSource is CustomContentSource)
				{
					pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_CustomContentSource_Error);
				}
				return;
			}
			externalConnectorSettingsSection.Visible = true;
			string value = null;
			string[] array2 = new string[contentSource.StartAddresses.Count];
			int num4 = 0;
			foreach (Uri startAddress6 in contentSource.StartAddresses)
			{
				string scheme = startAddress6.Scheme;
				IDictionary<string, string> registeredConnectorsInfo = CustomConnectorContentSource.GetRegisteredConnectorsInfo(base.CurrentSearchApplication);
				if (!registeredConnectorsInfo.TryGetValue(scheme, out value))
				{
					externalConnectorText.Visible = false;
					externalConnectorError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_CustomConnectorUnabletToRetrieve_Error);
					externalConnectorError.IsValid = false;
					pageLevelError.ErrorText = externalConnectorError.ErrorMessage;
					cmdOK.Enabled = false;
					return;
				}
				array2[num4++] = startAddress6.ToString();
			}
			FillStartAddressBox(array2);
			CreateExternalConnectorList(value);
			if (externalConnectorAppList.Items.Count == 0 || externalConnectorAppList.SelectedItem == null)
			{
				externalConnectorText.Visible = false;
				externalConnectorError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_CustomConnectorUndeployed_Error);
				externalConnectorError.IsValid = false;
				pageLevelError.ErrorText = externalConnectorError.ErrorMessage;
				cmdOK.Enabled = false;
			}
			externalConnectorAppList.Enabled = false;
			text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_TypeCustomConnectorRadio_Label);
		}
		nameTextBox.Text = contentSource.Name;
		string text5 = SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetLocCrawlStatus(contentSource.CrawlStatus, base.CurrentSearchApplication));
		string text6 = SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetLocContinuousCrawlStatus(contentSource.ContinuousCrawlStatus, base.CurrentSearchApplication));
		statusDetailsLabel.Text = text5;
		continuousCrawlStatusLabel.Text = text6;
		typeDetailsLabel.Text = SPHttpUtility.NoEncode(text2);
		SPWeb web = SPContext.GetContext(HttpContext.Current).Web;
		DateOptions dateOptions = new DateOptions(web.Locale.LCID.ToString(CultureInfo.InvariantCulture), (SPCalendarType)web.RegionalSettings.CalendarType, null, null, null, null, null);
		string text7 = (web.RegionalSettings.Time24 ? dateOptions.TimePattern24Hour : dateOptions.TimePattern12Hour);
		CrawlLog crawlLog = new CrawlLog(base.CurrentSearchApplication);
		crawlLog.TimeZone = GetTimeZone();
		DataTable recentCrawlsForContentSource = crawlLog.GetRecentCrawlsForContentSource(new List<int> { contentSource.Id }, 1);
		int count = recentCrawlsForContentSource.Rows.Count;
		if (count > 0)
		{
			DataRow dataRow = recentCrawlsForContentSource.Rows[0];
			DateTime dateTime = DateTime.MinValue;
			if (DBNull.Value != dataRow["StartTime"] && dataRow["StartTime"] != null)
			{
				dateTime = (DateTime)dataRow["StartTime"];
			}
			DateTime dateTime2 = GetTimeZone().UTCToLocalTime(dateTime);
			int num5 = (int)dataRow["CrawlType"];
			int num6 = num5;
			if (num6 == 1)
			{
				lastCrawlTypeLabel.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_FullCrawl_Text);
			}
			else
			{
				lastCrawlTypeLabel.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_IncrementalCrawl_Text);
			}
			if (contentSource.CrawlStarted.Year > 2000)
			{
				lastCrawlBeganLabel.Text = SPHttpUtility.NoEncode(dateTime2.ToShortDateString() + " " + dateTime2.ToString(text7, CultureInfo.InvariantCulture));
			}
			else
			{
				lastCrawlBeganLabel.Text = SPHttpUtility.NoEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_DetailsLastCrawledNever_Text));
			}
			if (DBNull.Value == dataRow["EndTime"])
			{
				ULS.SendTraceTag(1684891702u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EditContentSources page for {2} start time from OM: '{0}' and CrawHistory table UTC:'{1}' - local:'{3}'.", Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatDateTime(contentSource.CrawlStarted), Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatDateTime(dateTime), contentSource.Name + "(Id:" + contentSource.Id + ")", Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatDateTime(dateTime2));
				lastCrawlDurationLabel.Text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatTimeSpan(DateTime.UtcNow.Subtract(dateTime));
			}
			else
			{
				lastCrawlBeganLabel.Text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatDateTime(dateTime2);
				DateTime date = (DateTime)dataRow["EndTime"];
				DateTime dateTime3 = GetTimeZone().UTCToLocalTime(date);
				lastCrawlCompletedLabel.Text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatDateTime(dateTime3);
				lastCrawlDurationLabel.Text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.FormatTimeSpan(date.Subtract(dateTime));
			}
		}
		ViewCrawlHistoryLink.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("/_admin/search/CrawlLogCrawls.aspx?csid=" + contentSource.Id.ToString(CultureInfo.CurrentCulture), base.CurrentSearchApplication);
		if (string.IsNullOrEmpty(startAddressesTextBox.Text))
		{
			int count2 = contentSource.StartAddresses.Count;
			string[] array3 = new string[count2];
			for (int j = 0; j < count2; j++)
			{
				array3[j] = contentSource.StartAddresses[j].OriginalString;
			}
			FillStartAddressBox(array3);
		}
		Hashtable hashtable3 = new Hashtable();
		ArrayList arrayList2 = new ArrayList();
		int num7 = -1;
		int num8 = -1;
		int num9 = 0;
		foreach (ContentSource contentSource2 in content.ContentSources)
		{
			string description;
			if (contentSource2.IncrementalCrawlSchedule != null)
			{
				description = contentSource2.IncrementalCrawlSchedule.Description;
				if (!hashtable3.Contains(description))
				{
					if (contentSource2 == contentSource)
					{
						num8 = num9;
					}
					hashtable3.Add(description, num9++);
					arrayList2.Add(contentSource2.IncrementalCrawlSchedule);
				}
				else if (contentSource2 == contentSource)
				{
					num8 = (int)hashtable3[description];
				}
			}
			if (contentSource2.FullCrawlSchedule == null)
			{
				continue;
			}
			description = contentSource2.FullCrawlSchedule.Description;
			if (!hashtable3.Contains(description))
			{
				if (contentSource2 == contentSource)
				{
					num7 = num9;
				}
				hashtable3.Add(description, num9++);
				arrayList2.Add(contentSource2.FullCrawlSchedule);
			}
			else if (contentSource2 == contentSource)
			{
				num7 = (int)hashtable3[description];
			}
		}
		string item = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_NoSchedule_Text);
		scheduleFullDropDown.Items.Add(item);
		scheduleIncDropDown.Items.Add(item);
		if (arrayList2.Count > 0)
		{
			for (int k = 0; k < arrayList2.Count; k++)
			{
				string description2 = ((Schedule)arrayList2[k]).Description;
				scheduleFullDropDown.Items.Add(description2);
				scheduleIncDropDown.Items.Add(description2);
			}
		}
		scheduleFullDropDown.SelectedIndex = num7 + 1;
		scheduleIncDropDown.SelectedIndex = num8 + 1;
		nameTextBox.ReadOnly = contentSource.SystemCreated;
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		int num;
		try
		{
			num = int.Parse(base.Request.QueryString["cid"], NumberFormatInfo.CurrentInfo);
		}
		catch
		{
			pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_InvalidContentSourceId_Error);
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(base.CurrentSearchApplication);
		ContentSource contentSource = null;
		try
		{
			contentSource = content.ContentSources[num];
		}
		catch
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_InvalidContentSourceId_Error);
			pageLevelError.EncodedErrorText = string.Format(CultureInfo.CurrentCulture, format, new object[1] { FormatPageUrlWithSSAId("listcontentsources.aspx") });
			return;
		}
		if (!contentSource.SystemCreated && string.IsNullOrEmpty(startAddressesTextBox.Text) && !(contentSource is BusinessDataContentSource))
		{
			valStartAddresses.IsValid = false;
			return;
		}
		if (!contentSource.SystemCreated)
		{
			try
			{
				contentSource.Name = nameTextBox.Text;
			}
			catch (ArgumentException)
			{
				contentSourceNameError.IsValid = false;
				contentSourceNameError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_DuplicateName_Error);
				return;
			}
		}
		bool flag = true;
		if (contentSource is SharePointContentSource)
		{
			flag = MakeSharepointContentSource((SharePointContentSource)contentSource);
		}
		else if (contentSource is WebContentSource)
		{
			flag = MakeWebsiteContentSource((WebContentSource)contentSource);
		}
		else if (contentSource is FileShareContentSource)
		{
			flag = MakeHierarchicalContentSource((FileShareContentSource)contentSource);
		}
		else if (contentSource is ExchangePublicFolderContentSource)
		{
			flag = MakeExchangeContentSource((ExchangePublicFolderContentSource)contentSource);
		}
		else if (contentSource is O12BusinessDataContentSource)
		{
			flag = MakeO12BdcContentSource((O12BusinessDataContentSource)contentSource);
		}
		else if (contentSource is BusinessDataContentSource)
		{
			flag = MakeBdcContentSource((BusinessDataContentSource)contentSource);
		}
		else if (contentSource is LotusNotesContentSource)
		{
			flag = MakeHierarchicalContentSource((LotusNotesContentSource)contentSource);
		}
		else
		{
			if (!(contentSource is CustomConnectorContentSource))
			{
				if (contentSource is CustomContentSource)
				{
					pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_EditCustomContentSource_Error);
				}
				else
				{
					pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditContentSource_UnsupportedContentSource_Error);
				}
				return;
			}
			flag = MakeExternalConnectorContentSource((CustomConnectorContentSource)contentSource);
		}
		if (!flag)
		{
			return;
		}
		int num2 = 0;
		foreach (ContentSource contentSource2 in content.ContentSources)
		{
			if (contentSource2.Id != num)
			{
				num2++;
				continue;
			}
			break;
		}
		RedirectToCaller();
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		int num;
		try
		{
			num = int.Parse(base.Request.QueryString["cid"], NumberFormatInfo.CurrentInfo);
		}
		catch
		{
			RedirectToCaller();
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(base.CurrentSearchApplication);
		int num2 = 0;
		foreach (ContentSource contentSource in content.ContentSources)
		{
			if (contentSource.Id != num)
			{
				num2++;
				continue;
			}
			break;
		}
		RedirectToCaller();
	}

	private void RedirectToCaller()
	{
		string text = base.Request.QueryString["ReturnSelectionPage"];
		if (!string.IsNullOrEmpty(text))
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId(text), SPRedirectFlags.Default, HttpContext.Current);
		}
		else
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("ListContentSources.aspx"), SPRedirectFlags.Static, HttpContext.Current);
		}
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>");
		stringBuilder.Append("\r\n                    function OnLoad()\r\n                    {\r\n                        OnBaseLoad();\r\n\r\n                        // setup all the control bindings                        \r\n                        if(document.getElementById('");
		stringBuilder.Append(webSettingsCrawlCustomRadioButton.ClientID);
		stringBuilder.Append("'))\r\n                        {\r\n                            document.getElementById('");
		stringBuilder.Append(webSettingsCrawlCustomRadioButton.ClientID);
		stringBuilder.Append("').checkboxBindings = \r\n                                ['");
		stringBuilder.Append(webSettingsPageDepthCheckBox.ClientID);
		stringBuilder.Append("', '");
		stringBuilder.Append(webSettingsServerHopsCheckBox.ClientID);
		stringBuilder.Append("'];\r\n                            document.getElementById('");
		stringBuilder.Append(webSettingsPageDepthCheckBox.ClientID);
		stringBuilder.Append("').textboxBinding = '");
		stringBuilder.Append(webSettingsPageDepthTextBox.ClientID);
		stringBuilder.Append("';\r\n                            document.getElementById('");
		stringBuilder.Append(webSettingsServerHopsCheckBox.ClientID);
		stringBuilder.Append("').textboxBinding = '");
		stringBuilder.Append(webSettingsServerHopsTextBox.ClientID);
		stringBuilder.Append("';\r\n                            ClickRadioButton('");
		stringBuilder.Append(webSettingsCrawlCustomRadioButton.ClientID);
		stringBuilder.Append("', true);\r\n                        }\r\n\r\n                        // initialize the schedule stuff\r\n                        InitializeDropdown('");
		stringBuilder.Append(scheduleFullDropDown.ClientID);
		stringBuilder.Append("', 'full');\r\n                        InitializeDropdown('");
		stringBuilder.Append(scheduleIncDropDown.ClientID);
		stringBuilder.Append("', 'inc');\r\n                        ChangeScheduleDropDown(document.getElementById('");
		stringBuilder.Append(scheduleFullDropDown.ClientID);
		stringBuilder.Append("'), 'full');\r\n                        ChangeScheduleDropDown(document.getElementById('");
		stringBuilder.Append(scheduleIncDropDown.ClientID);
		stringBuilder.Append("'), 'inc');\r\n                    }\r\n\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    { \r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnLoad');\r\n\r\n                </script>\r\n            ");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__EditContentSourceScripts__", stringBuilder.ToString());
		RegisterBaseScripts();
	}

	private void DisableAllControls()
	{
		nameTextBox.Enabled = false;
		startAddressesTextBox.Enabled = false;
		scheduleFullDropDown.Enabled = false;
		scheduleIncDropDown.Enabled = false;
		fullCrawlLink.Enabled = false;
		incCrawlLink.Enabled = false;
		cmdOK.Enabled = false;
	}

	public void WebPageDepthValidation(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (!webSettingsSection.Visible || !webSettingsCrawlCustomRadioButton.Checked || !webSettingsPageDepthCheckBox.Checked)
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

	public void WebServerHopsValidation(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (!webSettingsSection.Visible || !webSettingsCrawlCustomRadioButton.Checked || !webSettingsServerHopsCheckBox.Checked)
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
