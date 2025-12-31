using System;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.ActivityFeed;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class PersonalSites : ProfileAdminPage
{
	private enum MenuItemIdEnum
	{
		Action_PersonalizationServicePermissions,
		Action_MySiteHostPermissions,
		Action_MySiteDefaultReaderPermissions
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxPersonalSite;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator vdtPersonalSite2;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxMySiteHostURLInAD;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxSearchCenter;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator vdtSearchCenter;

	protected InputFormDropDownList drpPeopleTarget;

	protected InputFormDropDownList drpDocumentTarget;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputForm PersonalSiteForm;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txbLocationTemplate;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txbEmailSenderName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnOk;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn2;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn3;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PeopleEditor upReadersList;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator ReadersListValidate;

	protected Panel advancedMySiteSettingsPanel;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormSection SocialSecurityTrimmerEnabledSection;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormSection MySiteSecondaryAdminSection;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtnSecTrimEnabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtnSecTrimCustomized;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxSecTrimFoldersToTrim;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxSecTrimFoldersToAllow;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtnSecTrimDisabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkNewsFeedEnabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkMigrateO14ActivitiesEnabled;

	protected InputFormLabel labelNewsFeedEnabledTimerJobDisabled;

	protected ControlPanelHyperLink hlNewsFeedEnabledTimerJobSettings;

	protected InputFormLabel labelMySiteMicroblogEMailsEnabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkMySiteMicroblogEMailsEnabled;

	protected InputFormLabel labelMySitesPublicEnabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkMySitesPublicEnabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkAccessDelegationOnMySiteCleanupEnabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkMySiteSecondaryAdminEnabled;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormSection SecondaryMySiteOwnerSection;

	protected InputFormLabel labelSecondaryMySiteOwner;

	protected PeopleEditor upSecondaryMySiteOwner;

	protected PeopleEditor upSecondaryMySiteAdmin;

	protected string mysitePortalUrl;

	private void RegisterJavascript()
	{
		string text = "\r\n\t\t        var txbLocationTemplate = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txbLocationTemplate.ClientID) + "');\r\n\t\t        txbLocationTemplate.disabled = true;\r\n\r\n\t\t        var txtboxPersonalSite = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtboxPersonalSite.ClientID) + "');\r\n\t\t        txtboxPersonalSite.disabled = true;\r\n\r\n\t\t        var rbtn1 = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(rbtn1.ClientID) + "');\r\n\t\t        rbtn1.disabled = true;\r\n\t\t        var rbtn2 = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(rbtn2.ClientID) + "');\r\n\t\t        rbtn2.disabled = true;\r\n\t\t        var rbtn3 = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(rbtn3.ClientID) + "');\r\n\t\t        rbtn3.disabled = true;\r\n";
		string script = "\r\n\t<Script language=\"javascript\">\r\n\t\t\tfunction _spBodyOnLoad()\r\n\t\t\t{\r\n" + (ProfileAdminPage.IsTenantAdmin ? text : string.Empty) + "\r\n                // Toggle the mysite cleanup section's controls as desired\r\n                UpdateMySiteCleanupControls();\r\n\t\t\t}\r\n\t\t\tfunction UpdateSecTrimControls()\r\n\t\t\t{\r\n\t\t\t\tvar rbtnSecTrimCustomized = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(rbtnSecTrimCustomized.ClientID) + "');\r\n\t\t\t\tvar txtboxSecTrimFoldersToTrim = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtboxSecTrimFoldersToTrim.ClientID) + "');\r\n\t\t\t\ttxtboxSecTrimFoldersToTrim.disabled = !rbtnSecTrimCustomized.checked;\r\n\t\t\t\tvar txtboxSecTrimFoldersToAllow = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtboxSecTrimFoldersToAllow.ClientID) + "');\r\n\t\t\t\ttxtboxSecTrimFoldersToAllow.disabled = !rbtnSecTrimCustomized.checked;\r\n\t\t\t}\r\n            function UpdateMySiteCleanupControls()\r\n\t\t\t{\r\n" + GetUpdateMySiteCleanupControlsScript() + "\r\n\t\t\t}\r\n\t</Script>\r\n";
		Page.ClientScript.RegisterStartupScript(GetType(), "__PageScript__", script);
	}

	protected override void OnPreRender(EventArgs e)
	{
		RegisterJavascript();
		base.OnPreRender(e);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		string key = "OverrideProfileAdminPersonalSitesAspx";
		if (SPFarm.Local.Properties.ContainsKey(key))
		{
			string text = "PersonalSitesOverridden";
			if (string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, text)))
			{
				string text2 = PersonalSpaceGlobal.EnsureTrailingSlash(SPContext.Current.Web.ServerRelativeUrl);
				string text3 = (string)SPFarm.Local.Properties[key];
				if (text3 != null)
				{
					string text4 = ProfileAdminPage.AppendApplicationIdToUri(text3);
					text4 += (text4.Contains("?") ? "&" : "?");
					text4 = text4 + text + "=1";
					SPUtility.Redirect(text2 + text4, SPRedirectFlags.UseSource | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				}
			}
		}
		SPSite site = SPContext.Current.Site;
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		Guid currentPartitionId = ProfileAdminPage.CurrentPartitionId;
		mysitePortalUrl = currentApplicationProxy.GetMySitePortalUrl(site.Zone, currentPartitionId);
		if (!Page.IsPostBack)
		{
			bool flag = false;
			try
			{
				txtboxPersonalSite.Text = mysitePortalUrl;
				if (txtboxMySiteHostURLInAD != null)
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						txtboxMySiteHostURLInAD.Text = GetMySiteHostURLInAD();
					});
				}
				if (currentApplicationProxy.CheckAdministrationAccess(UserProfileApplicationAdminRights.ManageSocialData) && !VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
				{
					PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = currentApplicationProxy.GetPluggableSocialSecurityTrimmerSettings(currentPartitionId);
					if (pluggableSocialSecurityTrimmerSettings.TrimmerDisabled)
					{
						rbtnSecTrimDisabled.Checked = true;
					}
					else if (pluggableSocialSecurityTrimmerSettings.TrimmerCustomized)
					{
						rbtnSecTrimCustomized.Checked = true;
					}
					else
					{
						rbtnSecTrimEnabled.Checked = true;
					}
					txtboxSecTrimFoldersToTrim.Text = GetText(pluggableSocialSecurityTrimmerSettings.UrlsToTrim);
					txtboxSecTrimFoldersToAllow.Text = GetText(pluggableSocialSecurityTrimmerSettings.UrlsToAllow);
					txtboxSecTrimFoldersToTrim.Enabled = rbtnSecTrimCustomized.Checked;
					txtboxSecTrimFoldersToAllow.Enabled = rbtnSecTrimCustomized.Checked;
				}
				else
				{
					SocialSecurityTrimmerEnabledSection.Visible = false;
				}
				chkNewsFeedEnabled.Checked = currentApplicationProxy.GetNewsFeedEnabled(currentPartitionId);
				if (chkMigrateO14ActivitiesEnabled != null)
				{
					chkMigrateO14ActivitiesEnabled.Checked = currentApplicationProxy.GetMigrateO14ActivitiesEnabled(currentPartitionId);
				}
				if (!ProfileAdminPage.IsTenantAdmin)
				{
					SPJobDefinition job = currentApplicationProxy.UserProfileApplication.GetJob<ActivityFeedUPAJob>();
					if (job == null || job.IsDisabled)
					{
						labelNewsFeedEnabledTimerJobDisabled.Visible = true;
					}
					if (job != null && job.IsDisabled)
					{
						hlNewsFeedEnabledTimerJobSettings.NavigateUrl = string.Concat("/_admin/JobEdit.aspx?JobId=", job.Id, "&Source=", SPHttpUtility.UrlKeyValueEncode(Page.Request.RawUrl));
						hlNewsFeedEnabledTimerJobSettings.Visible = true;
					}
				}
				if (chkMySiteMicroblogEMailsEnabled != null)
				{
					chkMySiteMicroblogEMailsEnabled.Checked = currentApplicationProxy.GetMySiteMicroblogEMailsEnabled(currentPartitionId);
				}
				if (chkMySitesPublicEnabled != null)
				{
					chkMySitesPublicEnabled.Checked = currentApplicationProxy.GetMySitesPublicEnabled(currentPartitionId);
				}
				if (chkAccessDelegationOnMySiteCleanupEnabled != null)
				{
					chkAccessDelegationOnMySiteCleanupEnabled.Checked = currentApplicationProxy.GetAccessDelegationOnMySiteCleanupEnabled(currentPartitionId);
				}
				string searchCenterUrl = Microsoft.Office.Server.Search.WebControls.SearchCommon.GetSearchCenterUrl();
				if (!string.IsNullOrEmpty(searchCenterUrl))
				{
					txtboxSearchCenter.Text = searchCenterUrl;
				}
				drpPeopleTarget.Items.Clear();
				drpDocumentTarget.Items.Clear();
				string text5 = StringResourceManager.GetString(LocStringId.SvrAdminFederationSetting_SearchCenterSelectScope_Label_Text);
				drpPeopleTarget.Items.Add(new ListItem(text5, "-1"));
				drpDocumentTarget.Items.Add(new ListItem(text5, "-1"));
				ScopeCache scopeCache = ScopeCache.GetScopeCache(ProfileAdminPage.CurrentApplicationServiceContext);
				if (scopeCache != null)
				{
					IEnumerable<ScopeInformation> sharedScopes = scopeCache.GetSharedScopes();
					foreach (ScopeInformation item in sharedScopes)
					{
						if (item.IsReady)
						{
							ListItem listItem = new ListItem(item.Name, item.ID.ToString(CultureInfo.InvariantCulture));
							drpPeopleTarget.Items.Add(listItem);
							if (item.ID == currentApplicationProxy.GetPeopleResultsScope(currentPartitionId))
							{
								listItem.Selected = true;
							}
							listItem = new ListItem(item.Name, item.ID.ToString(CultureInfo.InvariantCulture));
							drpDocumentTarget.Items.Add(listItem);
							if (item.ID == currentApplicationProxy.GetDocumentResultsScope(currentPartitionId))
							{
								listItem.Selected = true;
							}
						}
					}
				}
				upSecondaryMySiteOwner.CommaSeparatedAccounts = currentApplicationProxy.GetSecondaryMySiteOwner(currentPartitionId);
				if (PersonalSiteConfiguration.MySiteSecondaryAdminFlightOn())
				{
					chkMySiteSecondaryAdminEnabled.Checked = currentApplicationProxy.GetSecondaryMySiteAdminEnabled(currentPartitionId);
					upSecondaryMySiteAdmin.CommaSeparatedAccounts = currentApplicationProxy.GetSecondaryMySiteAdmin(currentPartitionId);
				}
				else if (MySiteSecondaryAdminSection != null)
				{
					MySiteSecondaryAdminSection.Visible = false;
				}
			}
			catch
			{
				flag = true;
			}
			try
			{
				PersonalSiteConfiguration instanceForProxy = PersonalSiteConfiguration.GetInstanceForProxy(currentApplicationProxy, currentPartitionId);
				if (instanceForProxy.PersonalSiteFormat == SiteNameFormat.Username_CollisionError)
				{
					rbtn1.Checked = true;
				}
				else if (instanceForProxy.PersonalSiteFormat == SiteNameFormat.Username_CollisionDomain)
				{
					rbtn2.Checked = true;
				}
				else if (instanceForProxy.PersonalSiteFormat == SiteNameFormat.Domain_Username)
				{
					rbtn3.Checked = true;
				}
				else
				{
					flag = true;
				}
				upReadersList.CommaSeparatedAccounts = instanceForProxy.PersonalSiteReaders;
				txbLocationTemplate.Text = instanceForProxy.PersonalSiteInclusion;
				txbEmailSenderName.Text = currentApplicationProxy.GetMySiteEmailSenderName(currentPartitionId);
			}
			catch
			{
				flag = true;
			}
			if (flag)
			{
				PageLevelError.ErrorTextLocId = LocStringId.SiteAdminPersonalSite_ErrorReadingDb_Text;
			}
		}
		if (PeopleSetup.OnlyBasicFeaturesInstalled())
		{
			advancedMySiteSettingsPanel.Visible = false;
			PersonalSiteForm.Description = StringResourceManager.GetString(LocStringId.SiteAdminPersonalSite_PageDescriptionBasic_Text);
		}
		if (SPContext.Current.Site.WebApplication.IsAdministrationWebApplication)
		{
			upReadersList.ForceClaims = true;
			upSecondaryMySiteOwner.ForceClaims = true;
		}
		base.OnLoad(e);
	}

	private void SaveMySiteSecondaryAdminSettings(UserProfileApplicationProxy upaProxy, Guid partitionID)
	{
		bool enable = chkMySiteSecondaryAdminEnabled != null && chkMySiteSecondaryAdminEnabled.Checked;
		upaProxy.SetSecondaryMySiteAdminEnabled(enable, partitionID);
		if (upSecondaryMySiteAdmin != null)
		{
			upSecondaryMySiteAdmin.Validate();
			if (upSecondaryMySiteAdmin.IsValid)
			{
				upaProxy.SetSecondaryMySiteAdmin(upSecondaryMySiteAdmin.CommaSeparatedAccounts, partitionID);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		btnOk.Click += btnOk_Click;
		btnCancel.Click += btnCancel_Click;
		base.OnInit(e);
	}

	private void btnOk_Click(object sender, EventArgs args)
	{
		upReadersList.Validate();
		if (!upReadersList.IsValid)
		{
			PageLevelError.ErrorTextLocId = LocStringId.SiteAdminPersonalSite_ErrorWritingDb_Text;
			return;
		}
		try
		{
			int num;
			if (rbtn1.Checked)
			{
				num = 1;
			}
			else if (rbtn2.Checked)
			{
				num = 2;
			}
			else
			{
				if (!rbtn3.Checked)
				{
					throw new Exception(StringResourceManager.GetString(LocStringId.Exception_PersonalSites_aspx_cs0));
				}
				num = 3;
			}
			if (num < 1 || num > 3)
			{
				throw new Exception(StringResourceManager.GetString(LocStringId.Exception_PersonalSites_aspx_cs1));
			}
			string text = txbLocationTemplate.Text;
			WriteSettings(text, num, upReadersList.CommaSeparatedAccounts);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930115172u, ULSCat.msoulscat_personalsites_aspx_cs, ULSTraceLevel.High, "Error on Manage Personal Sites Page: {0}.", ex);
			PageLevelError.ErrorTextLocId = LocStringId.SiteAdminPersonalSite_ErrorWritingDb_Text;
			return;
		}
		ProfileAdminPage.RedirectToManageUserProfileServiceApplicationPage(useSource: true);
	}

	private void btnCancel_Click(object sender, EventArgs args)
	{
		ProfileAdminPage.RedirectToManageUserProfileServiceApplicationPage(useSource: true);
	}

	private void WriteSettings(string strInclusion, int nNameFormat, string strReaders)
	{
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		Guid currentPartitionId = ProfileAdminPage.CurrentPartitionId;
		currentApplicationProxy.DemandAdministrationAccess(UserProfileApplicationAdminRights.ManageProfiles);
		SPUtility.ValidateFormDigest();
		try
		{
			ValidateUrl(txtboxPersonalSite, vdtPersonalSite2, required: true);
			ValidateUrl(txtboxSearchCenter, vdtSearchCenter, required: false);
			string absoluteUri = new Uri(txtboxPersonalSite.Text).AbsoluteUri;
			PersonalSiteConfiguration instanceForProxy = PersonalSiteConfiguration.GetInstanceForProxy(currentApplicationProxy, currentPartitionId);
			instanceForProxy.CommitPersonalSiteSettings(absoluteUri, strInclusion, (SiteNameFormat)nNameFormat, strReaders, instanceForProxy.IsPersonalSiteMultipleLanguage);
			currentApplicationProxy.ClearDataCache(currentPartitionId);
			currentApplicationProxy.SetMySitePortalUrl(absoluteUri, currentPartitionId);
			currentApplicationProxy.SetSearchCenterUrl(txtboxSearchCenter.Text, currentPartitionId);
			currentApplicationProxy.SetPeopleResultsScope(Convert.ToInt32(drpPeopleTarget.SelectedItem.Value, CultureInfo.InvariantCulture), currentPartitionId);
			currentApplicationProxy.SetDocumentResultsScope(Convert.ToInt32(drpDocumentTarget.SelectedItem.Value, CultureInfo.InvariantCulture), currentPartitionId);
			currentApplicationProxy.SetMySiteEmailSenderName(txbEmailSenderName.Text, currentPartitionId);
			if (SocialSecurityTrimmerEnabledSection.Visible)
			{
				PluggableSocialSecurityTrimmerSettings pluggableSocialSecurityTrimmerSettings = currentApplicationProxy.GetPluggableSocialSecurityTrimmerSettings(currentPartitionId);
				bool? trimmerEnabled = null;
				if (rbtnSecTrimEnabled.Checked)
				{
					trimmerEnabled = true;
				}
				else if (rbtnSecTrimDisabled.Checked)
				{
					trimmerEnabled = false;
				}
				List<Uri> urlsToTrim = pluggableSocialSecurityTrimmerSettings.UrlsToTrim;
				List<Uri> urlsToAllow = pluggableSocialSecurityTrimmerSettings.UrlsToAllow;
				if (!trimmerEnabled.HasValue)
				{
					urlsToTrim = GetUrls(txtboxSecTrimFoldersToTrim.Text);
					urlsToAllow = GetUrls(txtboxSecTrimFoldersToAllow.Text);
				}
				pluggableSocialSecurityTrimmerSettings.UpdateSettings(trimmerEnabled, urlsToTrim, urlsToAllow);
			}
			currentApplicationProxy.SetNewsFeedEnabled(chkNewsFeedEnabled.Checked, currentPartitionId);
			if (chkMigrateO14ActivitiesEnabled != null)
			{
				currentApplicationProxy.SetMigrateO14ActivitiesEnabled(chkMigrateO14ActivitiesEnabled.Checked, currentPartitionId);
			}
			if (chkMySiteMicroblogEMailsEnabled != null)
			{
				currentApplicationProxy.SetMySiteMicroblogEMailsEnabled(chkMySiteMicroblogEMailsEnabled.Checked, currentPartitionId);
			}
			if (chkMySitesPublicEnabled != null)
			{
				currentApplicationProxy.SetMySitesPublicEnabled(chkMySitesPublicEnabled.Checked, currentPartitionId);
			}
			if (chkAccessDelegationOnMySiteCleanupEnabled != null)
			{
				currentApplicationProxy.SetAccessDelegationOnMySiteCleanupEnabled(chkAccessDelegationOnMySiteCleanupEnabled.Checked, currentPartitionId);
			}
			upSecondaryMySiteOwner.Validate();
			if (upSecondaryMySiteOwner.IsValid)
			{
				currentApplicationProxy.SetSecondaryMySiteOwner(upSecondaryMySiteOwner.CommaSeparatedAccounts, currentPartitionId);
				if (PersonalSiteConfiguration.MySiteSecondaryAdminFlightOn())
				{
					SaveMySiteSecondaryAdminSettings(currentApplicationProxy, currentPartitionId);
				}
				return;
			}
			throw new AccountNotValidatedException(string.Empty);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930115173u, ULSCat.msoulscat_personalsites_aspx_cs, ULSTraceLevel.High, "Error on Manage Personal Sites Page: {0}.", ex);
			PageLevelError.ErrorTextLocId = LocStringId.SiteAdminPersonalSite_ErrorWritingDb_Text;
			throw;
		}
		finally
		{
			UserProfileApplicationProxy.IncrementDataCacheVersion(currentApplicationProxy, currentPartitionId);
		}
	}

	private void ValidateUrl(TextBox textBox, CustomValidator validator, bool required)
	{
		if (string.IsNullOrEmpty(textBox.Text) && !required)
		{
			validator.IsValid = true;
			return;
		}
		try
		{
			Uri uri = new Uri(textBox.Text);
			if (!SPUrlUtility.IsProtocolAllowed(uri.ToString()))
			{
				throw new FormatException("This URI scheme is not allowed: " + uri.Scheme);
			}
			validator.IsValid = true;
		}
		catch
		{
			validator.IsValid = false;
			PageLevelError.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralInputError_Text;
			throw;
		}
	}

	private static string GetText(List<Uri> urls)
	{
		using StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		foreach (Uri url in urls)
		{
			stringWriter.WriteLine(url.AbsoluteUri);
		}
		return stringWriter.ToString();
	}

	private static List<Uri> GetUrls(string text)
	{
		List<Uri> list = new List<Uri>();
		using StringReader stringReader = new StringReader(text);
		for (string text2 = stringReader.ReadLine(); text2 != null; text2 = stringReader.ReadLine())
		{
			if (!string.IsNullOrEmpty(text2))
			{
				list.Add(new Uri(text2));
			}
		}
		return list;
	}

	private static string GetMySiteHostURLInAD()
	{
		try
		{
			return ExtractMySiteHostURL(GetEntryProperty(GetFirstOrganizationContainerPath(GetExchangeEntryPath()), "msExchServiceEndPointURL"));
		}
		catch (COMException)
		{
			return string.Empty;
		}
	}

	private static string GetExchangeEntryPath()
	{
		return "LDAP://CN=Microsoft Exchange,CN=Services," + GetEntryProperty("LDAP://RootDSE", "configurationNamingContext");
	}

	private static string GetFirstOrganizationContainerPath(string entryPath)
	{
		using DirectoryEntry directoryEntry = new DirectoryEntry(entryPath);
		foreach (DirectoryEntry child in directoryEntry.Children)
		{
			if (child.SchemaClassName == "msExchOrganizationContainer")
			{
				return child.Path;
			}
		}
		return null;
	}

	private static string GetEntryProperty(string entryPath, string propertyName)
	{
		using DirectoryEntry directoryEntry = new DirectoryEntry(entryPath);
		System.DirectoryServices.PropertyCollection properties = directoryEntry.Properties;
		if (properties == null)
		{
			return null;
		}
		PropertyValueCollection propertyValueCollection = properties[propertyName];
		if (propertyValueCollection == null)
		{
			return null;
		}
		if (propertyValueCollection.Value == null)
		{
			return null;
		}
		return propertyValueCollection.Value.ToString();
	}

	private static string ExtractMySiteHostURL(string url)
	{
		if (url == null)
		{
			return string.Empty;
		}
		string text = "SPMySiteHostURL;";
		string value = ";";
		int num = url.IndexOf(text, StringComparison.OrdinalIgnoreCase);
		if (num == -1)
		{
			return string.Empty;
		}
		checked
		{
			int num2 = num + text.Length;
			int num3 = url.IndexOf(value, num2, StringComparison.OrdinalIgnoreCase);
			if (num3 == -1)
			{
				return url.Substring(num2);
			}
			return url.Substring(num2, num3 - num2);
		}
	}

	private string GetUpdateMySiteCleanupControlsScript()
	{
		string result = "";
		if (chkAccessDelegationOnMySiteCleanupEnabled != null)
		{
			result = "var chkAccessDelegationOnMySiteCleanupEnabled = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(chkAccessDelegationOnMySiteCleanupEnabled.ClientID) + "');\r\n\t\t\t\tvar upSecondaryMySiteOwner = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(upSecondaryMySiteOwner.ClientID) + "_upLevelDiv');\r\n\t\t\t\tupSecondaryMySiteOwner.disabled = !chkAccessDelegationOnMySiteCleanupEnabled.checked;";
		}
		return result;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public PersonalSites()
	{
	}
}
