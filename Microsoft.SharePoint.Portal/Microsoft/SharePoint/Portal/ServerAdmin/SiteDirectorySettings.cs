using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Administration;
using Microsoft.SharePoint.Portal.SiteDirectory;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.SoapServer;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.ServerAdmin;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SiteDirectorySettings : GlobalAdminPageBase
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected TextBox TxtSiteDirPath;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected CheckBox SiteDirEnforceNewListing;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected RadioButton SiteDirEntryReqCatOptionalRadioBttn;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected RadioButton SiteDirEntryReqOneCatMandatoryRadioBttn;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected RadioButton SiteDirEntryReqAllCatMandatoryRadioButton;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError pageLevelError;

	private PortalService m_portalService;

	private SPFarm farm = SPFarm.Local;

	private string referrerUrl = "";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		m_portalService = farm.Services.GetValue<PortalService>(string.Empty);
		if (m_portalService == null)
		{
			m_portalService = new PortalService(string.Empty, farm);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			string masterSiteDirectoryLocation = SiteDirectoryUtil.GetMasterSiteDirectoryLocation(m_portalService);
			if (!string.IsNullOrEmpty(masterSiteDirectoryLocation))
			{
				TxtSiteDirPath.Text = masterSiteDirectoryLocation;
			}
			SiteDirEnforceNewListing.Checked = m_portalService.EnforceNewListingForSites;
			if (!string.IsNullOrEmpty(m_portalService.SiteDirectoryEntryRequirements))
			{
				if (m_portalService.SiteDirectoryEntryRequirements.Equals(SiteDirectoryEntryRequirements.SiteDirectoryCatsOptional.ToString(), StringComparison.OrdinalIgnoreCase))
				{
					SiteDirEntryReqCatOptionalRadioBttn.Checked = true;
					SiteDirEntryReqOneCatMandatoryRadioBttn.Checked = false;
					SiteDirEntryReqAllCatMandatoryRadioButton.Checked = false;
				}
				if (m_portalService.SiteDirectoryEntryRequirements.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString(), StringComparison.OrdinalIgnoreCase))
				{
					SiteDirEntryReqCatOptionalRadioBttn.Checked = false;
					SiteDirEntryReqOneCatMandatoryRadioBttn.Checked = true;
					SiteDirEntryReqAllCatMandatoryRadioButton.Checked = false;
				}
				if (m_portalService.SiteDirectoryEntryRequirements.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString(), StringComparison.OrdinalIgnoreCase))
				{
					SiteDirEntryReqCatOptionalRadioBttn.Checked = false;
					SiteDirEntryReqOneCatMandatoryRadioBttn.Checked = false;
					SiteDirEntryReqAllCatMandatoryRadioButton.Checked = true;
				}
			}
			else
			{
				SiteDirEntryReqCatOptionalRadioBttn.Checked = true;
			}
			SiteDirEntryReqCatOptionalRadioBttn.Enabled = SiteDirEnforceNewListing.Checked;
			SiteDirEntryReqOneCatMandatoryRadioBttn.Enabled = SiteDirEnforceNewListing.Checked;
			SiteDirEntryReqAllCatMandatoryRadioButton.Enabled = SiteDirEnforceNewListing.Checked;
			if (base.Request.UrlReferrer != null)
			{
				referrerUrl = base.Request.UrlReferrer.PathAndQuery;
				ViewState["SiteDirectorySettingsPage_CentralAdmin_ReferrerUrl"] = referrerUrl;
			}
		}
		else
		{
			referrerUrl = ViewState["SiteDirectorySettingsPage_CentralAdmin_ReferrerUrl"] as string;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void BtnOK_Click(object sender, EventArgs e)
	{
		if (Page.IsValid)
		{
			try
			{
				DoValidation();
			}
			catch (SoapServerException ex)
			{
				pageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.MasterSiteDirectorySettings_URLValidation_Exception);
				ULS.SendTraceTag(946108269u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Exception encountered validating the Url. Exception: " + ex.ToString());
				return;
			}
			catch (SPException ex2)
			{
				pageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.MasterSiteDirectorySettings_URLValidation_Exception);
				ULS.SendTraceTag(946108270u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Exception encountered validating the Url. Exception: " + ex2.ToString());
				return;
			}
			catch (Exception ex3)
			{
				pageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.MasterSiteDirectorySettings_URLValidation_Exception);
				ULS.SendTraceTag(946108271u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Exception encountered validating the Url. Exception: " + ex3.ToString());
				return;
			}
			try
			{
				WriteToPortalService();
			}
			catch (SPException ex4)
			{
				pageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.MasterSiteDirectorySettings_SavingData_Exception);
				ULS.SendTraceTag(946108272u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Exception encountered trying to update virtual server properties. Exception: " + ex4.ToString());
				return;
			}
			if (!string.IsNullOrEmpty(referrerUrl))
			{
				SPUtility.Redirect(referrerUrl, SPRedirectFlags.Static, Context);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void CusValSiteDirPath_ServerValidate(object sender, ServerValidateEventArgs e)
	{
		if (e != null)
		{
			e.IsValid = ValidateUrl();
		}
	}

	private bool ValidateUrl()
	{
		if (!string.IsNullOrEmpty(TxtSiteDirPath.Text))
		{
			string text = TxtSiteDirPath.Text;
			if (SPUrlUtility.IsUrlFull(text))
			{
				return SPUrlUtility.IsProtocolAllowed(text);
			}
			return false;
		}
		return true;
	}

	private void DoValidation()
	{
		if (string.IsNullOrEmpty(TxtSiteDirPath.Text))
		{
			return;
		}
		string text = TxtSiteDirPath.Text;
		string text2 = EnsureUrlIsValid(text);
		string listName = null;
		string captureViewName = null;
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			using Webs webs = new Webs();
			webs.Credentials = CredentialCache.DefaultCredentials;
			webs.Url = StringUtils.ConcatUrls(text2, "_vti_bin/webs.asmx");
			text2 = webs.WebUrlFromPageUrl(text);
		}
		if (string.IsNullOrEmpty(text2))
		{
			return;
		}
		SiteDirectoryUtil.GetSiteDirectoryListInfo(text2, out listName, out captureViewName);
		if (string.IsNullOrEmpty(listName))
		{
			throw new SPException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.MasterSiteDirSettings_SiteList_Error), new object[1] { text2 }));
		}
		if (string.IsNullOrEmpty(captureViewName))
		{
			throw new SPException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.MasterSiteDirSettings_CaptureView_Error), new object[1] { text2 }));
		}
		Lists lists = new Lists();
		XmlNode xmlNode = null;
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			lists.Credentials = CredentialCache.DefaultCredentials;
			lists.Url = StringUtils.ConcatUrls(text2, "_vti_bin/lists.asmx");
			xmlNode = lists.GetList(listName);
		}
		if (xmlNode != null)
		{
			Views views = new Views();
			XmlNode xmlNode2 = null;
			bool flag = false;
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				views.Credentials = CredentialCache.DefaultCredentials;
				views.Url = StringUtils.ConcatUrls(text2, "_vti_bin/views.asmx");
				xmlNode2 = views.GetViewCollection(listName);
			}
			if (xmlNode2 == null)
			{
				return;
			}
			XmlNodeList childNodes = xmlNode2.ChildNodes;
			for (int i = 0; i < childNodes.Count; i = checked(i + 1))
			{
				if (childNodes[i].Attributes["DisplayName"].Value.Equals(captureViewName))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				throw new SPException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.MasterSiteDirSettings_CaptureView_Error), new object[1] { text2 }));
			}
			return;
		}
		throw new SPException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.MasterSiteDirSettings_SiteList_Error), new object[1] { text2 }));
	}

	private static string EnsureUrlIsValid(string strUrl)
	{
		if (strUrl.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
		{
			int length = strUrl.LastIndexOf("/", StringComparison.OrdinalIgnoreCase);
			strUrl = strUrl.Substring(0, length);
		}
		return strUrl;
	}

	private void WriteMasterSiteDirectoryLocation(string MasterSiteDirLoc)
	{
		if (string.IsNullOrEmpty(MasterSiteDirLoc))
		{
			m_portalService.MasterSiteDirectorySiteId = string.Empty;
			m_portalService.MasterSiteDirectoryWebId = string.Empty;
			return;
		}
		try
		{
			using SPSite sPSite = new SPSite(MasterSiteDirLoc);
			using SPWeb sPWeb = sPSite.OpenWeb();
			m_portalService.MasterSiteDirectorySiteId = sPSite.ID.ToString("D", CultureInfo.InvariantCulture);
			m_portalService.MasterSiteDirectoryWebId = sPWeb.ID.ToString("D", CultureInfo.InvariantCulture);
		}
		catch (FileNotFoundException)
		{
		}
	}

	private void WriteToPortalService()
	{
		WriteMasterSiteDirectoryLocation(TxtSiteDirPath.Text);
		ULS.SendTraceTag(946108273u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Ssettings being updated. Site Directory Path set to: " + TxtSiteDirPath.Text);
		m_portalService.EnforceNewListingForSites = SiteDirEnforceNewListing.Checked;
		ULS.SendTraceTag(946108274u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Settings being updated. Enforce Listing New sites set to: " + SiteDirEnforceNewListing.Checked);
		if (SiteDirEnforceNewListing.Checked)
		{
			foreach (string key in Page.Request.Form.Keys)
			{
				if (key.Contains("SiteDirEntryRequirementsRadioGroup"))
				{
					if (SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form).Equals("SiteDirEntryReqCatOptionalRadioBttn"))
					{
						m_portalService.SiteDirectoryEntryRequirements = SiteDirectoryEntryRequirements.SiteDirectoryCatsOptional.ToString();
						ULS.SendTraceTag(946108275u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Settings being updated. SiteDirectory Entry requirements set to: No Site Categories are mandatory. ");
						break;
					}
					if (SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form).Equals("SiteDirEntryReqOneCatMandatoryRadioBttn"))
					{
						m_portalService.SiteDirectoryEntryRequirements = SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString();
						ULS.SendTraceTag(946108276u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Settings being updated. SiteDirectory Entry requirements set to: One Site Category is mandatory. ");
						break;
					}
					if (SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form).Equals("SiteDirEntryReqAllCatMandatoryRadioButton"))
					{
						m_portalService.SiteDirectoryEntryRequirements = SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString();
						ULS.SendTraceTag(946108277u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Settings being updated. SiteDirectory Entry requirements set to: All Site Categories are mandatory. ");
						break;
					}
				}
			}
		}
		else
		{
			m_portalService.SiteDirectoryEntryRequirements = SiteDirectoryEntryRequirements.SiteDirectoryCatsOptional.ToString();
		}
		m_portalService.Update();
		ULS.SendTraceTag(946108278u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "MasterSiteDirectorySettingsPage: Settings successfully updated.");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SiteDirectorySettings()
	{
	}
}
