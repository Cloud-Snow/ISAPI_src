using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Remoting;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Connector.BDC;
using Microsoft.Office.Server.Search.Connector.BDC.SPBDC;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public abstract class ManageContentSource : SearchApplicationAdminPageBase
{
	private class LobSystemInstanceComparer : IComparer<ILobSystemInstance>
	{
		public int Compare(ILobSystemInstance x, ILobSystemInstance y)
		{
			if (x == null)
			{
				throw new ArgumentNullException("x");
			}
			if (y == null)
			{
				throw new ArgumentNullException("y");
			}
			return string.Compare(GetDisplayName(x), GetDisplayName(y), StringComparison.CurrentCulture);
		}

		internal static string GetDisplayName(ILobSystemInstance lobSystemInstance)
		{
			return GetLocalizedName(lobSystemInstance);
		}

		private static string GetLocalizedName(IMetadataObject metadataObject)
		{
			if (!metadataObject.ContainsLocalizedDisplayName())
			{
				return metadataObject.GetDefaultDisplayName();
			}
			return metadataObject.GetLocalizedDisplayName();
		}
	}

	private class O12LobSystemInstanceComparer : IComparer<Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance>
	{
		public int Compare(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance x, Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance y)
		{
			if (x == null)
			{
				throw new ArgumentNullException("x");
			}
			if (y == null)
			{
				throw new ArgumentNullException("y");
			}
			return string.Compare(GetLocalizedName(x), GetLocalizedName(y), StringComparison.CurrentCulture);
		}

		internal static string GetLocalizedName(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance lsi)
		{
			if (!lsi.ContainsLocalizedDisplayName())
			{
				return lsi.GetDefaultDisplayName();
			}
			return lsi.GetLocalizedDisplayName();
		}
	}

	protected PageLevelError pageLevelError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormTextBox nameTextBox;

	protected InputFormCustomValidator contentSourceNameError;

	protected InputFormSection startAddressSection;

	protected InputFormTextBox startAddressesTextBox;

	protected InputFormCustomValidator startAddressesError;

	protected InputFormRadioButton spSettingsCrawlAllRadioButton;

	protected InputFormRadioButton spSettingsCrawlSiteRadioButton;

	protected InputFormRadioButton spContinuousCrawlRadioButton;

	protected InputFormRadioButton spIncrementalCrawlRadioButton;

	protected InputFormSectionHelpText continuousCrawlScheduleHelp;

	protected InputFormRadioButton webSettingsCrawlPageRadioButton;

	protected InputFormRadioButton webSettingsCrawlSiteRadioButton;

	protected InputFormRadioButton webSettingsCrawlCustomRadioButton;

	protected InputFormCheckBox webSettingsPageDepthCheckBox;

	protected InputFormTextBox webSettingsPageDepthTextBox;

	protected InputFormCheckBox webSettingsServerHopsCheckBox;

	protected InputFormTextBox webSettingsServerHopsTextBox;

	protected InputFormRadioButton fileSettingsCrawlAllRadioButton;

	protected InputFormRadioButton fileSettingsCrawlOnlyRadioButton;

	protected InputFormLabel o12BdcAppText;

	protected InputFormRadioButton o12BdcSettingsAllAppsRadioButton;

	protected InputFormRadioButton o12BdcSettingsSomeAppsRadioButton;

	protected InputFormCheckBoxList o12BdcSettingsAppList;

	protected InputFormCustomValidator o12BdcError;

	protected InputFormLabel bdcAppText;

	protected InputFormRadioButton bdcSettingsAllAppsRadioButton;

	protected InputFormRadioButton bdcSettingsSomeAppsRadioButton;

	protected InputFormCheckBoxList bdcSettingsAppList;

	protected InputFormCustomValidator bdcError;

	protected InputFormDropDownList bdcServiceApplicationProxiesDropDownList;

	protected InputFormRadioButtonList externalConnectorAppList;

	protected InputFormCustomValidator externalConnectorError;

	protected InputFormLabel externalConnectorText;

	protected InputFormDropDownList scheduleFullDropDown;

	protected InputFormDropDownList scheduleIncDropDown;

	protected InputFormLabel incrementalCrawlScheduleLabel;

	protected InputFormHyperLink fullCrawlLink;

	protected InputFormHyperLink incCrawlLink;

	protected InputFormDropDownList priorityDropDown;

	protected TextBoxLoc fullScheduleNew;

	protected TextBoxLoc fullScheduleNewIndex;

	protected TextBoxLoc fullScheduleNewName;

	protected TextBoxLoc incScheduleNew;

	protected TextBoxLoc incScheduleNewIndex;

	protected TextBoxLoc incScheduleNewName;

	protected InputFormButtonAtBottom cmdOK;

	protected InputFormButtonAtBottom cmdCancel;

	private SPTimeZone timeZone;

	protected SPTimeZone GetTimeZone()
	{
		if (timeZone == null)
		{
			SPContext current = SPContext.Current;
			timeZone = current.RegionalSettings.TimeZone;
		}
		return timeZone;
	}

	protected internal bool MakeSharepointContentSource(SharePointContentSource spCS)
	{
		spCS.EnableContinuousCrawls = spContinuousCrawlRadioButton.Checked;
		if (!MakeStartAddresses(spCS))
		{
			return false;
		}
		MakeSchedules(spCS);
		SetPriority(spCS);
		return WriteContentSource(spCS);
	}

	protected internal bool MakeWebsiteContentSource(WebContentSource webCS)
	{
		if (webSettingsCrawlPageRadioButton.Checked)
		{
			webCS.MaxPageEnumerationDepth = 0;
			webCS.MaxSiteEnumerationDepth = 0;
		}
		else if (webSettingsCrawlSiteRadioButton.Checked)
		{
			webCS.MaxPageEnumerationDepth = int.MaxValue;
			webCS.MaxSiteEnumerationDepth = 0;
		}
		else
		{
			if (!webSettingsCrawlCustomRadioButton.Checked)
			{
				return false;
			}
			if (webSettingsPageDepthCheckBox.Checked)
			{
				webCS.MaxPageEnumerationDepth = int.Parse(webSettingsPageDepthTextBox.Text, NumberFormatInfo.CurrentInfo);
			}
			else
			{
				webCS.MaxPageEnumerationDepth = int.MaxValue;
			}
			if (webSettingsServerHopsCheckBox.Checked)
			{
				webCS.MaxSiteEnumerationDepth = int.Parse(webSettingsServerHopsTextBox.Text, NumberFormatInfo.CurrentInfo);
			}
			else
			{
				webCS.MaxSiteEnumerationDepth = int.MaxValue;
			}
		}
		if (!MakeStartAddresses(webCS))
		{
			return false;
		}
		MakeSchedules(webCS);
		SetPriority(webCS);
		return WriteContentSource(webCS);
	}

	protected internal bool MakeHierarchicalContentSource(HierarchicalContentSource hierCS)
	{
		if (fileSettingsCrawlAllRadioButton.Checked)
		{
			hierCS.FollowDirectories = true;
		}
		else
		{
			if (!fileSettingsCrawlOnlyRadioButton.Checked)
			{
				return false;
			}
			hierCS.FollowDirectories = false;
		}
		if (!MakeStartAddresses(hierCS))
		{
			return false;
		}
		MakeSchedules(hierCS);
		SetPriority(hierCS);
		return WriteContentSource(hierCS);
	}

	protected internal bool MakeExchangeContentSource(ExchangePublicFolderContentSource exchangeCS)
	{
		if (fileSettingsCrawlAllRadioButton.Checked)
		{
			exchangeCS.FollowDirectories = true;
		}
		else
		{
			if (!fileSettingsCrawlOnlyRadioButton.Checked)
			{
				return false;
			}
			exchangeCS.FollowDirectories = false;
		}
		if (!MakeExchangeStartAddresses(exchangeCS))
		{
			return false;
		}
		MakeSchedules(exchangeCS);
		SetPriority(exchangeCS);
		return WriteContentSource(exchangeCS);
	}

	protected internal bool MakeTopicPagesContentSource(TopicPagesContentSource topicPagesCS)
	{
		if (fileSettingsCrawlAllRadioButton.Checked)
		{
			topicPagesCS.FollowDirectories = true;
		}
		else
		{
			if (!fileSettingsCrawlOnlyRadioButton.Checked)
			{
				return false;
			}
			topicPagesCS.FollowDirectories = false;
		}
		if (!MakeTopicPagesStartAddresses(topicPagesCS))
		{
			return false;
		}
		MakeSchedules(topicPagesCS);
		SetPriority(topicPagesCS);
		return WriteContentSource(topicPagesCS);
	}

	protected internal bool MakeO12BdcContentSource(O12BusinessDataContentSource bdcCS)
	{
		Dictionary<Uri, int> dictionary = new Dictionary<Uri, int>();
		string searchAppName = string.Empty;
		string bdcAppName = string.Empty;
		foreach (Uri startAddress in bdcCS.StartAddresses)
		{
			if (string.IsNullOrEmpty(searchAppName))
			{
				O12BusinessDataContentSource.ParseStartAddress(startAddress, out searchAppName, out bdcAppName);
			}
			dictionary.Add(startAddress, 0);
		}
		Dictionary<Uri, int> dictionary2 = new Dictionary<Uri, int>();
		if (o12BdcSettingsAllAppsRadioButton.Checked)
		{
			Uri key = O12BusinessDataContentSource.ConstructStartAddress(searchAppName, string.Empty);
			dictionary2.Add(key, 0);
		}
		else if (o12BdcSettingsSomeAppsRadioButton.Checked)
		{
			foreach (ListItem item in o12BdcSettingsAppList.Items)
			{
				if (item.Selected)
				{
					try
					{
						Uri key2 = O12BusinessDataContentSource.ConstructStartAddress(searchAppName, SPHttpUtility.HtmlDecode(item.Value));
						dictionary2.Add(key2, bdcSettingsAppList.Items.IndexOf(item));
					}
					catch (ArgumentException)
					{
						string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcStartAddress_Error);
						o12BdcError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format, new object[1] { item.Value });
						o12BdcError.IsValid = false;
						return false;
					}
				}
			}
		}
		if (o12BdcSettingsAppList.Items.Count > 0 && dictionary2.Count == 0)
		{
			o12BdcError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcNoSelectedApps_Error);
			o12BdcError.IsValid = false;
			return false;
		}
		foreach (KeyValuePair<Uri, int> item2 in dictionary2)
		{
			try
			{
				if (!dictionary.ContainsKey(item2.Key))
				{
					bdcCS.StartAddresses.Add(item2.Key);
				}
			}
			catch (ArgumentException)
			{
				string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcDupApp_Error);
				ListItem listItem2 = o12BdcSettingsAppList.Items[item2.Value];
				o12BdcError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format2, new object[1] { SPHttpUtility.HtmlDecode(listItem2.Text) });
				o12BdcError.IsValid = false;
				return false;
			}
		}
		foreach (KeyValuePair<Uri, int> item3 in dictionary)
		{
			if (!dictionary2.ContainsKey(item3.Key))
			{
				bdcCS.StartAddresses.Remove(item3.Key);
			}
		}
		MakeSchedules(bdcCS);
		SetPriority(bdcCS);
		return WriteContentSource(bdcCS);
	}

	protected internal bool MakeBdcContentSource(BusinessDataContentSource bdcCS)
	{
		if (bdcServiceApplicationProxiesDropDownList.SelectedItem == null)
		{
			return false;
		}
		string value = bdcServiceApplicationProxiesDropDownList.SelectedItem.Value;
		Dictionary<Uri, int> dictionary = new Dictionary<Uri, int>();
		foreach (Uri startAddress in bdcCS.StartAddresses)
		{
			dictionary.Add(startAddress, 0);
		}
		Dictionary<Uri, int> dictionary2 = new Dictionary<Uri, int>();
		if (bdcSettingsAllAppsRadioButton.Checked)
		{
			Uri key2 = BusinessDataContentSource.ConstructStartAddress(value, Guid.Empty);
			dictionary2.Add(key2, 0);
		}
		else if (bdcSettingsSomeAppsRadioButton.Checked)
		{
			foreach (ListItem item in bdcSettingsAppList.Items)
			{
				if (item.Selected)
				{
					try
					{
						Uri key3 = new Uri(SPHttpUtility.HtmlDecode(item.Value));
						dictionary2.Add(key3, bdcSettingsAppList.Items.IndexOf(item));
					}
					catch (ArgumentException)
					{
						string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcStartAddress_Error);
						bdcError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format, new object[1] { item.Value });
						bdcError.IsValid = false;
						return false;
					}
				}
			}
		}
		if (bdcSettingsAppList.Items.Count > 0 && dictionary2.Count == 0)
		{
			bdcError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcNoSelectedApps_Error);
			bdcError.IsValid = false;
			return false;
		}
		foreach (KeyValuePair<Uri, int> item2 in dictionary2)
		{
			try
			{
				if (!dictionary.ContainsKey(item2.Key))
				{
					bdcCS.StartAddresses.Add(item2.Key);
				}
			}
			catch (ArgumentException)
			{
				string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcDupApp_Error);
				ListItem listItem2 = bdcSettingsAppList.Items[item2.Value];
				bdcError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format2, new object[1] { SPHttpUtility.HtmlDecode(listItem2.Text) });
				bdcError.IsValid = false;
				return false;
			}
		}
		foreach (KeyValuePair<Uri, int> item3 in dictionary)
		{
			if (!dictionary2.ContainsKey(item3.Key))
			{
				bdcCS.StartAddresses.Remove(item3.Key);
			}
		}
		MakeSchedules(bdcCS);
		SetPriority(bdcCS);
		return WriteContentSource(bdcCS);
	}

	protected internal bool MakeExternalConnectorContentSource(CustomConnectorContentSource exCS)
	{
		if (externalConnectorAppList.SelectedItem == null)
		{
			externalConnectorError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_CustomConnector_NoConnectorSelected_Error);
			externalConnectorError.IsValid = false;
			return false;
		}
		char[] separator = new char[2] { '\n', '\r' };
		string text = string.Empty;
		List<Uri> list = new List<Uri>();
		try
		{
			string[] array = startAddressesTextBox.Text.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			foreach (string text2 in array)
			{
				text = text2.Trim();
				if (!string.IsNullOrEmpty(text))
				{
					Uri uri = new Uri(text);
					if (!string.Equals(uri.Scheme, externalConnectorAppList.SelectedItem.Value))
					{
						startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_GeneralStartAddress_Error), new object[1] { text });
						startAddressesError.IsValid = false;
						return false;
					}
					list.Add(uri);
				}
			}
			exCS.StartAddresses.Set(list.ToArray());
		}
		catch (UriFormatException)
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressInvalidFormat_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentException)
		{
			string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressDuplicate_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format2, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch
		{
			string format3 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressUnknown_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format3, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		MakeSchedules(exCS);
		return WriteContentSource(exCS);
	}

	protected internal static bool WriteContentSource(ContentSource cs)
	{
		try
		{
			cs.Update();
		}
		catch
		{
			return false;
		}
		return true;
	}

	protected internal void SetPriority(ContentSource cs)
	{
		if (string.Compare(CrawlPriority.High.ToString(), priorityDropDown.SelectedValue, StringComparison.OrdinalIgnoreCase) == 0)
		{
			cs.CrawlPriority = CrawlPriority.High;
		}
		else
		{
			cs.CrawlPriority = CrawlPriority.Normal;
		}
	}

	protected internal bool MakeStartAddresses(ContentSource cs)
	{
		char[] separator = new char[2] { '\n', '\r' };
		string text = string.Empty;
		List<Uri> list = new List<Uri>();
		try
		{
			string[] array = startAddressesTextBox.Text.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			foreach (string text2 in array)
			{
				text = text2.Trim();
				if (!string.IsNullOrEmpty(text))
				{
					list.Add(new Uri(text));
				}
			}
		}
		catch (UriFormatException)
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressInvalidFormat_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentException)
		{
			string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressDuplicate_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format2, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch
		{
			string format3 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressUnknown_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format3, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		try
		{
			cs.StartAddresses.Set(list.ToArray());
		}
		catch (UriFormatException)
		{
			string format4 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressInvalidFormat_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format4, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentOutOfRangeException ex4)
		{
			string format5 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_GeneralStartAddress_Error);
			if (cs is SharePointContentSource { SharePointCrawlBehavior: SharePointCrawlBehavior.CrawlVirtualServers })
			{
				format5 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_SharepointStartAddressInvalid_Error);
			}
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format5, new object[1] { ex4.ActualValue });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentException ex5)
		{
			string format6 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressDuplicateSsp_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format6, new object[1] { ex5.ParamName });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (InvalidOperationException)
		{
			startAddressesError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressRemoval_Error);
			startAddressesError.IsValid = false;
			return false;
		}
		catch (RemotingException ex7)
		{
			string text3 = string.Empty;
			if (ex7.InnerException != null && ex7.InnerException.Data.Contains("error"))
			{
				object obj2 = ex7.InnerException.Data["error"];
				text3 = obj2.ToString();
			}
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_GeneralStartAddress_Error), new object[1] { text3 });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (COMException ex8)
		{
			startAddressesError.ErrorMessage = ex8.Message;
			startAddressesError.IsValid = false;
			return false;
		}
		return true;
	}

	protected internal bool MakeExchangeStartAddresses(ContentSource cs)
	{
		char[] separator = new char[2] { '\n', '\r' };
		string empty = string.Empty;
		string text = string.Empty;
		List<Uri> list = new List<Uri>();
		try
		{
			string[] array = startAddressesTextBox.Text.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			foreach (string text2 in array)
			{
				empty = text2.Trim();
				text = empty;
				if (!string.IsNullOrEmpty(empty))
				{
					empty = ExchangePublicFolderContentSource.ConstructExchangeStartAddress(empty);
					list.Add(new Uri(empty));
				}
			}
		}
		catch (UriFormatException)
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressInvalidFormat_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentException)
		{
			string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressDuplicate_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format2, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch
		{
			string format3 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressUnknown_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format3, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		try
		{
			cs.StartAddresses.Set(list.ToArray());
		}
		catch (UriFormatException)
		{
			string format4 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressInvalidFormat_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format4, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentOutOfRangeException ex4)
		{
			string format5 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_GeneralStartAddress_Error);
			if (cs is SharePointContentSource { SharePointCrawlBehavior: SharePointCrawlBehavior.CrawlVirtualServers })
			{
				format5 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_SharepointStartAddressInvalid_Error);
			}
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format5, new object[1] { ex4.ActualValue });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentException ex5)
		{
			string format6 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressDuplicateSsp_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format6, new object[1] { ex5.ParamName });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (InvalidOperationException)
		{
			startAddressesError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressRemoval_Error);
			startAddressesError.IsValid = false;
			return false;
		}
		catch (RemotingException ex7)
		{
			string text3 = string.Empty;
			if (ex7.InnerException != null && ex7.InnerException.Data.Contains("error"))
			{
				object obj2 = ex7.InnerException.Data["error"];
				text3 = obj2.ToString();
			}
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_GeneralStartAddress_Error), new object[1] { text3 });
			startAddressesError.IsValid = false;
			return false;
		}
		return true;
	}

	protected internal bool MakeTopicPagesStartAddresses(ContentSource cs)
	{
		char[] separator = new char[2] { '\n', '\r' };
		string empty = string.Empty;
		string text = string.Empty;
		List<Uri> list = new List<Uri>();
		try
		{
			string[] array = startAddressesTextBox.Text.Split(separator, StringSplitOptions.RemoveEmptyEntries);
			foreach (string text2 in array)
			{
				empty = text2.Trim();
				text = empty;
				if (!string.IsNullOrEmpty(empty))
				{
					try
					{
						empty = TopicPagesContentSource.ConstructTopicPagesStartAddress(empty);
						list.Add(new Uri(empty));
					}
					catch (ArgumentOutOfRangeException)
					{
					}
				}
			}
		}
		catch (UriFormatException)
		{
			string format = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressInvalidFormat_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentException)
		{
			string format2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressDuplicate_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format2, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch
		{
			string format3 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressUnknown_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format3, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		try
		{
			cs.StartAddresses.Set(list.ToArray());
		}
		catch (UriFormatException)
		{
			string format4 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressInvalidFormat_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format4, new object[1] { text });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentOutOfRangeException ex5)
		{
			string format5 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_GeneralStartAddress_Error);
			if (cs is SharePointContentSource { SharePointCrawlBehavior: SharePointCrawlBehavior.CrawlVirtualServers })
			{
				format5 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_SharepointStartAddressInvalid_Error);
			}
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format5, new object[1] { ex5.ActualValue });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (ArgumentException ex6)
		{
			string format6 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressDuplicateSsp_Error);
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, format6, new object[1] { ex6.ParamName });
			startAddressesError.IsValid = false;
			return false;
		}
		catch (InvalidOperationException)
		{
			startAddressesError.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_StartAddressRemoval_Error);
			startAddressesError.IsValid = false;
			return false;
		}
		catch (RemotingException ex8)
		{
			string text3 = string.Empty;
			if (ex8.InnerException != null && ex8.InnerException.Data.Contains("error"))
			{
				object obj2 = ex8.InnerException.Data["error"];
				text3 = obj2.ToString();
			}
			startAddressesError.ErrorMessage = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_GeneralStartAddress_Error), new object[1] { text3 });
			startAddressesError.IsValid = false;
			return false;
		}
		return true;
	}

	protected internal void MakeSchedules(ContentSource cs)
	{
		try
		{
			int num = int.Parse(fullScheduleNewIndex.Text, NumberFormatInfo.CurrentInfo);
			if (num == 0)
			{
				cs.FullCrawlSchedule = null;
			}
			else if (!string.IsNullOrEmpty(fullScheduleNew.Text))
			{
				Schedule schedule = MakeNewSchedule(fullScheduleNew.Text);
				if (schedule != null)
				{
					cs.FullCrawlSchedule = schedule;
				}
			}
			else
			{
				string text = scheduleFullDropDown.Items[num].Text;
				cs.FullCrawlSchedule = FindSchedule(text);
			}
			num = int.Parse(incScheduleNewIndex.Text, NumberFormatInfo.CurrentInfo);
			if (num == 0)
			{
				if (!spContinuousCrawlRadioButton.Checked)
				{
					cs.IncrementalCrawlSchedule = null;
				}
				else
				{
					cs.IncrementalCrawlSchedule = SharePointContentSource.CreateDefaultIncScheduleForContinuousCrawl(base.CurrentSearchApplication);
				}
			}
			else if (!string.IsNullOrEmpty(incScheduleNew.Text))
			{
				Schedule schedule2 = MakeNewSchedule(incScheduleNew.Text);
				if (schedule2 != null)
				{
					cs.IncrementalCrawlSchedule = schedule2;
				}
			}
			else
			{
				string text2 = scheduleIncDropDown.Items[num].Text;
				cs.IncrementalCrawlSchedule = FindSchedule(text2);
			}
		}
		catch (FormatException)
		{
			cs.FullCrawlSchedule = null;
		}
	}

	protected Schedule FindSchedule(string desc)
	{
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(base.CurrentSearchApplication);
		foreach (ContentSource contentSource in content.ContentSources)
		{
			if (contentSource.FullCrawlSchedule != null && contentSource.FullCrawlSchedule.Description == desc)
			{
				return contentSource.FullCrawlSchedule;
			}
			if (contentSource.IncrementalCrawlSchedule != null && contentSource.IncrementalCrawlSchedule.Description == desc)
			{
				return contentSource.IncrementalCrawlSchedule;
			}
		}
		return null;
	}

	protected Schedule MakeNewSchedule(string parameters)
	{
		Schedule schedule = null;
		string text = ";";
		string[] array = parameters.Split(text.ToCharArray());
		if (array[0] == "daily")
		{
			schedule = new DailySchedule(base.CurrentSearchApplication);
			DailySchedule dailySchedule = schedule as DailySchedule;
			dailySchedule.DaysInterval = int.Parse(array[1], NumberFormatInfo.CurrentInfo);
			dailySchedule.StartHour = int.Parse(array[2], NumberFormatInfo.CurrentInfo);
			dailySchedule.StartMinute = 0;
			if (array[3] == "checked")
			{
				dailySchedule.RepeatInterval = int.Parse(array[4], NumberFormatInfo.CurrentInfo);
				dailySchedule.RepeatDuration = int.Parse(array[5], NumberFormatInfo.CurrentInfo);
			}
		}
		else if (array[0] == "weekly")
		{
			schedule = new WeeklySchedule(base.CurrentSearchApplication);
			WeeklySchedule weeklySchedule = schedule as WeeklySchedule;
			weeklySchedule.WeeksInterval = int.Parse(array[1], NumberFormatInfo.CurrentInfo);
			DaysOfWeek daysOfWeek = (DaysOfWeek)0;
			daysOfWeek = (DaysOfWeek)((int)daysOfWeek | ((array[2] == "checked") ? 2 : 0));
			daysOfWeek = (DaysOfWeek)((int)daysOfWeek | ((array[3] == "checked") ? 4 : 0));
			daysOfWeek = (DaysOfWeek)((int)daysOfWeek | ((array[4] == "checked") ? 8 : 0));
			daysOfWeek = (DaysOfWeek)((int)daysOfWeek | ((array[5] == "checked") ? 16 : 0));
			daysOfWeek = (DaysOfWeek)((int)daysOfWeek | ((array[6] == "checked") ? 32 : 0));
			daysOfWeek = (DaysOfWeek)((int)daysOfWeek | ((array[7] == "checked") ? 64 : 0));
			daysOfWeek = (DaysOfWeek)((int)daysOfWeek | ((array[8] == "checked") ? 1 : 0));
			weeklySchedule.DaysOfWeek = daysOfWeek;
			weeklySchedule.StartHour = int.Parse(array[9], NumberFormatInfo.CurrentInfo);
			weeklySchedule.StartMinute = 0;
			if (array[10] == "checked")
			{
				weeklySchedule.RepeatInterval = int.Parse(array[11], NumberFormatInfo.CurrentInfo);
				weeklySchedule.RepeatDuration = int.Parse(array[12], NumberFormatInfo.CurrentInfo);
			}
		}
		else if (array[0] == "monthly")
		{
			schedule = new MonthlyDateSchedule(base.CurrentSearchApplication);
			MonthlyDateSchedule monthlyDateSchedule = schedule as MonthlyDateSchedule;
			monthlyDateSchedule.DaysOfMonth = (DaysOfMonth)Math.Pow(2.0, int.Parse(array[1], NumberFormatInfo.CurrentInfo) - 1);
			MonthsOfYear monthsOfYear = (MonthsOfYear)0;
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[2] == "checked") ? 1 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[3] == "checked") ? 2 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[4] == "checked") ? 4 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[5] == "checked") ? 8 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[6] == "checked") ? 16 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[7] == "checked") ? 32 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[8] == "checked") ? 64 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[9] == "checked") ? 128 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[10] == "checked") ? 256 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[11] == "checked") ? 512 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[12] == "checked") ? 1024 : 0));
			monthsOfYear = (MonthsOfYear)((int)monthsOfYear | ((array[13] == "checked") ? 2048 : 0));
			monthlyDateSchedule.MonthsOfYear = monthsOfYear;
			monthlyDateSchedule.StartHour = int.Parse(array[14], NumberFormatInfo.CurrentInfo);
			monthlyDateSchedule.StartMinute = 0;
			if (array[15] == "checked")
			{
				monthlyDateSchedule.RepeatInterval = int.Parse(array[16], NumberFormatInfo.CurrentInfo);
				monthlyDateSchedule.RepeatDuration = int.Parse(array[17], NumberFormatInfo.CurrentInfo);
			}
		}
		return schedule;
	}

	protected void CreateBdcServiceApplicationProxyList()
	{
		if (base.IsPostBack && bdcServiceApplicationProxiesDropDownList.Items.Count != 0)
		{
			return;
		}
		foreach (SPServiceApplicationProxyGroup bDCServiceApplicationProxyGroupName in BusinessDataContentSource.GetBDCServiceApplicationProxyGroupNames())
		{
			SPServiceContext context = SPServiceContext.GetContext(bDCServiceApplicationProxyGroupName, SPSiteSubscriptionIdentifier.Default);
			BdcServiceApplicationProxy bdcServiceApplicationProxy = (BdcServiceApplicationProxy)context.GetDefaultProxy(typeof(BdcServiceApplicationProxy));
			if (!(bdcServiceApplicationProxy == null))
			{
				string value = bDCServiceApplicationProxyGroupName.Name;
				if (string.IsNullOrEmpty(value))
				{
					value = "Default";
				}
				if (bdcServiceApplicationProxiesDropDownList.Items.FindByText(bdcServiceApplicationProxy.DisplayName) == null)
				{
					bdcServiceApplicationProxiesDropDownList.Items.Add(new ListItem(bdcServiceApplicationProxy.DisplayName, value));
				}
			}
		}
		CreateBdcApplicationList(this, null);
	}

	protected void CreateO12BdcApplicationList(ContentSource cs)
	{
		string searchAppName = string.Empty;
		string bdcAppName = string.Empty;
		IEnumerator enumerator = cs.StartAddresses.GetEnumerator();
		try
		{
			if (enumerator.MoveNext())
			{
				Uri startAddress = (Uri)enumerator.Current;
				O12BusinessDataContentSource.ParseStartAddress(startAddress, out searchAppName, out bdcAppName);
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
		O12BusinessDataContentSource.SetBdcThreadContext(searchAppName);
		if (o12BdcSettingsAppList.Items.Count > 0)
		{
			return;
		}
		List<Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance> list = new List<Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance>();
		foreach (Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance value in Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ApplicationRegistry.GetLobSystemInstances().Values)
		{
			list.Add(value);
		}
		list.Sort(new O12LobSystemInstanceComparer());
		foreach (Microsoft.Office.Server.ApplicationRegistry.MetadataModel.LobSystemInstance item in list)
		{
			ListItem listItem = new ListItem();
			listItem.Text = SPHttpUtility.HtmlEncode(O12LobSystemInstanceComparer.GetLocalizedName(item));
			listItem.Value = SPHttpUtility.HtmlEncode(item.Name);
			o12BdcSettingsAppList.Items.Add(listItem);
		}
	}

	protected void CreateBdcApplicationList(object sender, EventArgs args)
	{
		if (bdcServiceApplicationProxiesDropDownList.SelectedItem == null)
		{
			return;
		}
		int num = 0;
		string value = bdcServiceApplicationProxiesDropDownList.SelectedItem.Value;
		List<ILobSystemInstance> lobSystemInstances = BusinessDataContentSource.GetLobSystemInstances(value, Guid.Empty);
		lobSystemInstances.Sort(new LobSystemInstanceComparer());
		bdcSettingsAppList.Items.Clear();
		bdcAppText.Visible = false;
		foreach (ILobSystemInstance item in lobSystemInstances)
		{
			if (Util.HasProperty("ShowInSearchUI", item))
			{
				SPBdcUri sPBdcUri = new SPBdcUri(value);
				sPBdcUri.PartitionId = Guid.Empty;
				sPBdcUri.LobSystemInstance = item;
				num++;
				ListItem listItem = new ListItem();
				listItem.Text = SPHttpUtility.HtmlEncode(LobSystemInstanceComparer.GetDisplayName(item));
				listItem.Value = SPHttpUtility.HtmlEncode(sPBdcUri.ToUri(useLobSystemName: true).OriginalString);
				bdcSettingsAppList.Items.Add(listItem);
			}
		}
		if (num == 0)
		{
			bdcAppText.Visible = true;
			bdcAppText.LabelText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_BdcNoAppsWarning_Text);
		}
	}

	protected void CheckBdcContentSources(out bool otherBdc, out bool allApps)
	{
		string value = bdcServiceApplicationProxiesDropDownList.SelectedItem.Value;
		otherBdc = false;
		allApps = false;
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(base.CurrentSearchApplication);
		foreach (ContentSource contentSource in content.ContentSources)
		{
			if (!(contentSource is BusinessDataContentSource))
			{
				continue;
			}
			for (int i = 0; i < contentSource.StartAddresses.Count; i++)
			{
				Guid partitionId = Guid.Empty;
				string bdcAppName = string.Empty;
				string lobSystemName = string.Empty;
				string lobSystemInstanceName = string.Empty;
				BusinessDataContentSource.ParseStartAddress(contentSource.StartAddresses[i], out bdcAppName, out lobSystemName, out lobSystemInstanceName, out partitionId);
				if (string.Equals(value, bdcAppName, StringComparison.Ordinal))
				{
					if (string.IsNullOrEmpty(lobSystemInstanceName))
					{
						allApps = true;
						break;
					}
					otherBdc = true;
				}
			}
			break;
		}
	}

	protected void RegisterBaseScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>\r\n                    function OnBaseLoad()\r\n                    {\r\n                        var continuousCrawlRadioButton = document.getElementById('");
		stringBuilder.Append(spContinuousCrawlRadioButton.ClientID);
		stringBuilder.Append("');\r\n                        if(continuousCrawlRadioButton!= null && continuousCrawlRadioButton.checked == true)\r\n                        {\r\n                            ShowCrawlScheduleOptions('continuous')\r\n                        }\r\n                        else\r\n                        {\r\n                            ShowCrawlScheduleOptions('incremental');\r\n                        }\r\n                    ");
		stringBuilder.Append("document.getElementById('");
		stringBuilder.Append(fullCrawlLink.ClientID);
		stringBuilder.Append("').onclick = function()\r\n                            {\r\n                                OpenEditSchedule('");
		stringBuilder.Append(scheduleFullDropDown.ClientID);
		stringBuilder.Append("', 'full'); \r\n                                return false;\r\n                            }\r\n                        document.getElementById('");
		stringBuilder.Append(incCrawlLink.ClientID);
		stringBuilder.Append("').onclick = function()\r\n                            {\r\n                                OpenEditSchedule('");
		stringBuilder.Append(scheduleIncDropDown.ClientID);
		stringBuilder.Append("', 'inc'); \r\n                                return false;\r\n                            }\r\n                    }");
		stringBuilder.Append("\r\n                    function ConfirmDisableContinuousCrawl()\r\n                    {\r\n                        if( confirm('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentSourceList_DisableContinuous_Text)));
		stringBuilder.Append("') )\r\n                        {\r\n                            ShowCrawlScheduleOptions('incremental')\r\n                        }\r\n                        else\r\n                        {\r\n                            var continuousCrawlRadioButton = document.getElementById('");
		stringBuilder.Append(spContinuousCrawlRadioButton.ClientID);
		stringBuilder.Append("');\r\n                            continuousCrawlRadioButton.checked = true;\r\n                        }\r\n                    }\r\n                    function ResetIncrementalScheduleForContinuous()\r\n                    {\r\n                        var incCrawlScheduleDropDownField = document.getElementById('");
		stringBuilder.Append(scheduleIncDropDown.ClientID);
		stringBuilder.Append("');\r\n                        incCrawlScheduleDropDownField.selectedIndex = 0;\r\n                        ShowCrawlScheduleOptions('continuous')\r\n                    }\r\n                    function ShowCrawlScheduleOptions(crawlOption)\r\n                    {\r\n                        var incCrawlLinkSection = document.getElementById('incCrawlLinkSection');\r\n                        var prioritySectionSeperator = document.getElementById('CrawlPrioritySection_Seperator');\r\n                        var prioritySectionValue = document.getElementById('CrawlPrioritySection_Value');\r\n                        var incCrawlScheduleDropDownField = document.getElementById('");
		stringBuilder.Append(scheduleIncDropDown.ClientID);
		stringBuilder.Append("');\r\n                        var defaultItem;\r\n                        if(crawlOption == 'continuous')\r\n                        {\r\n                            defaultItem = '");
		stringBuilder.Append(SharePointContentSource.CreateDefaultIncScheduleForContinuousCrawl(base.CurrentSearchApplication).Description);
		stringBuilder.Append("';\r\n                            prioritySectionSeperator.style.display = 'none';\r\n                            prioritySectionValue.style.display = 'none';\r\n                        }\r\n                        else\r\n                        {\r\n                            defaultItem = '");
		stringBuilder.Append(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_NoSchedule_Text));
		stringBuilder.Append("';\r\n                            prioritySectionSeperator.style.display = '';\r\n                            prioritySectionValue.style.display = '';\r\n                        }\r\n                        var index = incCrawlScheduleDropDownField.selectedIndex;\r\n                        incCrawlScheduleDropDownField.options[0] = new Option(defaultItem, defaultItem);\r\n                        incCrawlScheduleDropDownField.selectedIndex = index;\r\n\r\n                        ChangeScheduleDropDown(incCrawlScheduleDropDownField, 'inc');\r\n                    }\r\n\r\n                    function ClickRadioButton(radioName, init)\r\n                    {\r\n                        var radio = document.getElementById(radioName);\r\n                        if(radio==null || !radio.checkboxBindings) return;\r\n                        if(radio.checked)\r\n                        {\r\n                            for(var i = 0; i < radio.checkboxBindings.length; ++i)\r\n                            {\r\n                                var check = document.getElementById(radio.checkboxBindings[i]);\r\n                                check.disabled = false;\r\n                                if(check.textboxBinding) ClickCheckBox(check, init);\r\n                            }\r\n                        }\r\n                        else\r\n                        {\r\n                            for(var i = 0; i < radio.checkboxBindings.length; ++i)\r\n                            {\r\n                                var check = document.getElementById(radio.checkboxBindings[i]);\r\n                                check.disabled = true;\r\n                                check.checked = false;\r\n                                if(check.textboxBinding) ClickCheckBox(check, init);\r\n                            }\r\n                        }\r\n                    }");
		stringBuilder.Append("\r\n                    function ClickCheckBox(check, init)\r\n                    {\r\n                        if(check.checked)\r\n                        {\r\n                            var text = document.getElementById(check.textboxBinding);\r\n                            if(!init) text.value = '0';\r\n                            text.disabled = false;\r\n                        }\r\n                        else\r\n                        {\r\n                            var text = document.getElementById(check.textboxBinding);\r\n                            text.value = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_Unlimited_Text)));
		stringBuilder.Append("';\r\n                            text.disabled = true;\r\n                        }\r\n                    }");
		stringBuilder.Append("\r\n                    function CheckKeyIsNumber()\r\n                    {\r\n                        var key = String.fromCharCode(window.event.keyCode);\r\n                        if(!key.match(/\\d/))\r\n                        {\r\n                            return false;\r\n                        }\r\n                    }");
		stringBuilder.Append("\r\n                    var fullSchedules = new Array();\r\n                    var incSchedules = new Array();\r\n                    var g_callbackDropdown; // these are used to hackishly pass params to the callback\r\n                    var g_callbackType;\r\n                    function OpenEditSchedule(dropdownName, type)\r\n                    {\r\n                        var dropdown = document.getElementById(dropdownName);\r\n                        g_callbackDropdown = dropdown;\r\n                        g_callbackType = type;\r\n\r\n                        // make up the url to send to the schedule page\r\n                        var gotoUrl = '");
		stringBuilder.Append(FormatPageUrlWithSSAId("EditSchedule.aspx"));
		stringBuilder.Append("';\r\n                        var index = dropdown.selectedIndex;\r\n                        var continuousCrawlRadioButton = document.getElementById('");
		stringBuilder.Append(spContinuousCrawlRadioButton.ClientID);
		stringBuilder.Append("');\r\n                        if(index != 0 || (type == 'inc' && continuousCrawlRadioButton != null && continuousCrawlRadioButton.checked))\r\n                        {\r\n                            if(type == 'full' && fullSchedules[index] != undefined && fullSchedules[index] != '')\r\n                            {\r\n                                gotoUrl += '&params=' + fullSchedules[index];\r\n                            }\r\n                            else if(type == 'inc' && incSchedules[index] != undefined && incSchedules[index] != '')\r\n                            {\r\n                                gotoUrl += '&params=' + incSchedules[index];\r\n                            }\r\n                            else\r\n                            {\r\n                                gotoUrl += '&scheduleDescription=' + dropdown.options[index].value + '&';\r\n                            }\r\n                        }\r\n\r\n                        var options = {width:720, height:550};\r\n                        SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() { SP.UI.ModalDialog.commonModalDialogOpen(gotoUrl, options, EditScheduleCallback, null); });\r\n                        \r\n                    }");
		stringBuilder.Append("\r\n                    function EditScheduleCallback(dialogResult, returnValue)\r\n                    {\r\n                        if((dialogResult == 1) && returnValue)\r\n                        {\r\n                            // make a new item in the dropdown\r\n                            var len = g_callbackDropdown.length;\r\n                            g_callbackDropdown.options[len] = new Option(returnValue[0], returnValue[0]);\r\n                            g_callbackDropdown.selectedIndex = len;\r\n                            \r\n                            // store the values\r\n                            if(g_callbackType == 'full') fullSchedules[len] = returnValue[1];\r\n                            else if(g_callbackType == 'inc') incSchedules[len] = returnValue[1];\r\n\r\n                            // set everything appropriatly\r\n                            ChangeScheduleDropDown(g_callbackDropdown, g_callbackType);\r\n                        }\r\n                    }");
		stringBuilder.Append("\r\n                    function ChangeScheduleDropDown(dropdown, type)\r\n                    {\r\n                        var linkName = '';\r\n                        var indexName = '';\r\n                        var newName = '';\r\n                        var newNameName = '';\r\n                        if(type == 'full')\r\n                        {\r\n                            linkName = '");
		stringBuilder.Append(fullCrawlLink.ClientID);
		stringBuilder.Append("';\r\n                            indexName = '");
		stringBuilder.Append(fullScheduleNewIndex.ClientID);
		stringBuilder.Append("';\r\n                            newName = '");
		stringBuilder.Append(fullScheduleNew.ClientID);
		stringBuilder.Append("';\r\n                            newNameName = '");
		stringBuilder.Append(fullScheduleNewName.ClientID);
		stringBuilder.Append("';\r\n                        }\r\n                        else if(type == 'inc')\r\n                        {\r\n                            linkName = '");
		stringBuilder.Append(incCrawlLink.ClientID);
		stringBuilder.Append("';\r\n                            indexName = '");
		stringBuilder.Append(incScheduleNewIndex.ClientID);
		stringBuilder.Append("';\r\n                            newName = '");
		stringBuilder.Append(incScheduleNew.ClientID);
		stringBuilder.Append("';\r\n                            newNameName = '");
		stringBuilder.Append(incScheduleNewName.ClientID);
		stringBuilder.Append("';\r\n                        }\r\n                        else\r\n                        {\r\n                            alert('ChangeScheduleDropDown - invalid type');\r\n                            return;\r\n                        }\r\n\r\n                        // set the correct label\r\n                        var index = dropdown.selectedIndex;\r\n                        var continuousCrawlRadioButton = document.getElementById('");
		stringBuilder.Append(spContinuousCrawlRadioButton.ClientID);
		stringBuilder.Append("');\r\n                        if(index > 0 || (type == 'inc' && continuousCrawlRadioButton != null && continuousCrawlRadioButton.checked))\r\n                        {\r\n                            document.getElementById(linkName).innerText = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_ScheduleEditLink_Text)));
		stringBuilder.Append("';\r\n                        }\r\n                        else\r\n                        {\r\n                            document.getElementById(linkName).innerText = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddContentSource_ScheduleCreateNewLink_Text)));
		stringBuilder.Append("';\r\n                        }\r\n\r\n                        // record the index\r\n                        document.getElementById(indexName).value = index;\r\n\r\n                        // record the schedule params\r\n                        var scheduleParams = '';\r\n                        if(type == 'full' && fullSchedules[index] != undefined) scheduleParams = fullSchedules[index];\r\n                        else if(type == 'inc' && incSchedules[index] != undefined) scheduleParams = incSchedules[index];\r\n\r\n                        document.getElementById(newName).value = scheduleParams;\r\n\r\n                        // record the schedule name\r\n                        document.getElementById(newNameName).value = dropdown.options[index].text;\r\n                    }");
		stringBuilder.Append("\r\n                    function InitializeDropdown(dropdownName, type)\r\n                    {\r\n                        var dropdown = document.getElementById(dropdownName);\r\n                        var oldIndex;\r\n                        var oldParams;\r\n                        var oldName;\r\n                        if(type == 'full')\r\n                        {\r\n                            oldIndex = document.getElementById('");
		stringBuilder.Append(fullScheduleNewIndex.ClientID);
		stringBuilder.Append("').value;\r\n                            oldParams = document.getElementById('");
		stringBuilder.Append(fullScheduleNew.ClientID);
		stringBuilder.Append("').value;\r\n                            oldName = document.getElementById('");
		stringBuilder.Append(fullScheduleNewName.ClientID);
		stringBuilder.Append("').value;\r\n                        }\r\n                        else if(type == 'inc')\r\n                        {\r\n                            oldIndex = document.getElementById('");
		stringBuilder.Append(incScheduleNewIndex.ClientID);
		stringBuilder.Append("').value;\r\n                            oldParams = document.getElementById('");
		stringBuilder.Append(incScheduleNew.ClientID);
		stringBuilder.Append("').value;\r\n                            oldName = document.getElementById('");
		stringBuilder.Append(incScheduleNewName.ClientID);
		stringBuilder.Append("').value;\r\n                        }\r\n                        else\r\n                        {\r\n                            alert('InitializeDropdown - invalid type');\r\n                            return;\r\n                        }\r\n                        var len = dropdown.length;\r\n\r\n                        // only add anything back if we had selected a newly created schedule\r\n                        if(oldIndex >= len)\r\n                        {\r\n                            // add the item to the list\r\n                            dropdown.options[len] = new Option(oldName, oldName);\r\n                            dropdown.selectedIndex = len;\r\n\r\n                            // update the schedules array\r\n                            if(type == 'full') fullSchedules[len] = oldParams;\r\n                            else if(type == 'inc') incSchedules[len] = oldParams;\r\n                        }\r\n                    }\r\n\r\n                </script>\r\n            ");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__ManageContentSourceScripts__", stringBuilder.ToString());
	}

	protected void CreateExternalConnectorList(string connectorUsed)
	{
		if (externalConnectorAppList.Items.Count > 0)
		{
			return;
		}
		IDictionary<string, string> registeredConnectorsInfo = CustomConnectorContentSource.GetRegisteredConnectorsInfo(base.CurrentSearchApplication);
		int num = 0;
		foreach (string key in registeredConnectorsInfo.Keys)
		{
			ListItem listItem = new ListItem();
			if (registeredConnectorsInfo.TryGetValue(key, out var value))
			{
				listItem.Text = SPHttpUtility.HtmlEncode(value);
				listItem.Value = SPHttpUtility.HtmlEncode(key);
				externalConnectorAppList.Items.Add(listItem);
				if (string.Equals(value, connectorUsed, StringComparison.OrdinalIgnoreCase))
				{
					externalConnectorAppList.SelectedIndex = num;
				}
				num++;
			}
		}
	}

	internal void FillStartAddressBox(string[] addresses)
	{
		if (addresses != null && addresses.Length > 0)
		{
			Array.Sort(addresses);
			for (int i = 0; i < addresses.Length; i++)
			{
				InputFormTextBox inputFormTextBox = startAddressesTextBox;
				inputFormTextBox.Text = inputFormTextBox.Text + addresses[i] + "\n";
			}
		}
	}

	internal void PopulatePriorityDropDown(ContentSource cs)
	{
		priorityDropDown.Items.Clear();
		priorityDropDown.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_PriorityNormal_Text), CrawlPriority.Normal.ToString()));
		priorityDropDown.Items.Add(new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_PriorityHigh_Text), CrawlPriority.High.ToString()));
		if (cs == null)
		{
			priorityDropDown.SelectedIndex = 0;
			return;
		}
		try
		{
			priorityDropDown.SelectedValue = ((int)cs.CrawlPriority).ToString(CultureInfo.InvariantCulture);
		}
		catch
		{
		}
	}

	internal void PopulateFollowDicotriesRadioButtons(bool followDirectories)
	{
		if (followDirectories)
		{
			fileSettingsCrawlAllRadioButton.Checked = true;
		}
		else
		{
			fileSettingsCrawlOnlyRadioButton.Checked = true;
		}
	}

	internal void PopulateContinuousCrawlSettings(bool enableContinuousCrawls)
	{
		spContinuousCrawlRadioButton.Checked = enableContinuousCrawls;
		spIncrementalCrawlRadioButton.Checked = !enableContinuousCrawls;
		spContinuousCrawlRadioButton.Attributes["onclick"] = "ResetIncrementalScheduleForContinuous()";
		if (enableContinuousCrawls)
		{
			spIncrementalCrawlRadioButton.Attributes["onclick"] = "ConfirmDisableContinuousCrawl()";
		}
		else
		{
			spIncrementalCrawlRadioButton.Attributes["onclick"] = "ShowCrawlScheduleOptions('incremental')";
		}
	}

	internal void PopulateSharePointCrawlBehaviorRadioButtons(SharePointCrawlBehavior crawlBehavior)
	{
		switch (crawlBehavior)
		{
		case SharePointCrawlBehavior.CrawlSites:
			spSettingsCrawlSiteRadioButton.Checked = true;
			break;
		case SharePointCrawlBehavior.CrawlVirtualServers:
			spSettingsCrawlAllRadioButton.Checked = true;
			break;
		}
	}

	internal void PopulateWebContentSettings(int maxPageEnumerationDepth, int maxSiteEnumerationDepth)
	{
		if (maxPageEnumerationDepth == 0 && maxSiteEnumerationDepth == 0)
		{
			webSettingsCrawlPageRadioButton.Checked = true;
			webSettingsPageDepthTextBox.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_Unlimited_Text);
			webSettingsServerHopsTextBox.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_Unlimited_Text);
			return;
		}
		if (maxPageEnumerationDepth == int.MaxValue && maxSiteEnumerationDepth == 0)
		{
			webSettingsCrawlSiteRadioButton.Checked = true;
			webSettingsPageDepthTextBox.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_Unlimited_Text);
			webSettingsServerHopsTextBox.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_Unlimited_Text);
			return;
		}
		webSettingsCrawlCustomRadioButton.Checked = true;
		if (maxPageEnumerationDepth == int.MaxValue)
		{
			webSettingsPageDepthCheckBox.Checked = false;
			webSettingsPageDepthTextBox.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_Unlimited_Text);
		}
		else
		{
			webSettingsPageDepthCheckBox.Checked = true;
			webSettingsPageDepthTextBox.Text = maxPageEnumerationDepth.ToString(NumberFormatInfo.CurrentInfo);
		}
		if (maxSiteEnumerationDepth == int.MaxValue)
		{
			webSettingsServerHopsCheckBox.Checked = false;
			webSettingsServerHopsTextBox.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddContentSource_Unlimited_Text);
		}
		else
		{
			webSettingsServerHopsCheckBox.Checked = true;
			webSettingsServerHopsTextBox.Text = maxSiteEnumerationDepth.ToString(NumberFormatInfo.CurrentInfo);
		}
	}
}
