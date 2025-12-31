using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class CreatePersonalSpace : PersonalAdminPage
{
	private const string c_QueryStringError = "Error";

	private const string c_QueryStringLanguage = "Lang";

	private const string c_QueryStringMountSiteId = "MountSiteId";

	private const string c_QueryStringMountWebId = "MountWebId";

	private const string c_QueryStringMountItemUniqueId = "MountItemUniqueId";

	private const string c_QueryStringMountItemTitle = "MountItemTitle";

	private const string c_QueryStringLicenseAssignmentResponse = "username";

	protected InputForm InputForm1;

	protected InputFormDropDownList ddlLanguages;

	protected InputFormButtonAtBottom btnOK;

	protected InputFormButtonAtBottom btnCancel;

	protected PageLevelError PageLevelError1;

	protected HiddenField HiddenErrorField;

	protected ImageLoc ImageProgress;

	protected LabelLoc TextProgress;

	protected Literal BodyText;

	private bool IsLicenseAssignmentResponse { get; set; }

	protected void Page_Load(object sender, EventArgs args)
	{
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "Error");
		if (!string.IsNullOrEmpty(value))
		{
			if (!int.TryParse(value, out var result))
			{
				result = 4704;
			}
			ImageProgress.Visible = false;
			TextProgress.Visible = false;
			PageLevelError1.ErrorTextLocIdNum = result;
			return;
		}
		if (SPRequestParameterUtility.HasParameter(HttpContext.Current.Request, "username"))
		{
			IsLicenseAssignmentResponse = true;
			string text = SPRequestParameterUtility.TryGetValue<string>(HttpContext.Current.Request, "username");
			string text2 = ((base.Profile != null) ? base.Profile.AccountName : string.Empty);
			if (!string.IsNullOrWhiteSpace(text))
			{
				ULS.SendTraceTag(6329630u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OneDrive license assigned. Response = [{0}]. User = [{1}]", text, text2);
			}
			else
			{
				ULS.SendTraceTag(6329631u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OneDrive license assigned, empty string returned in the query parameter. User = [{0}] ", text2);
			}
		}
		MySiteRedirect(Page, base.PersonalSite, base.PersonalWeb);
		SPReliabilityMonitorBase.WriteStartTag(5575616u, "My Site Redirection page has been hit.");
		ULS.PerfmonIncrement(PCID.PersonalSite_RedirectHitCount, 1L);
		UserProfile userProfile = FetchUserProfile();
		if (userProfile == null)
		{
			return;
		}
		string value2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "Lang");
		SPLanguageCollection installedLanguages = SPControl.GetContextWeb(HttpContext.Current).RegionalSettings.InstalledLanguages;
		if (string.IsNullOrEmpty(value2) && userProfile.ProfileManager.IsPersonalSiteMultipleLanguage && installedLanguages.Count > 1)
		{
			ConfigurePageForMLSDialog(installedLanguages);
			return;
		}
		if (Page.IsPostBack)
		{
			using (SPLongOperation sPLongOperation = new SPLongOperation(Page))
			{
				string valueToEncode = StringResourceManager.GetString(LocStringId.CreatePersonalSpace_Help_Text);
				sPLongOperation.LeadingHTML = SPHttpUtility.HtmlEncode(valueToEncode);
				sPLongOperation.Begin();
				SPUtility.ValidateFormDigest();
				string strRedirectPage = CreateMySite(value2);
				sPLongOperation.End(strRedirectPage);
				return;
			}
		}
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "CreateMySiteRepost", "document.forms[0].submit();");
	}

	protected void MySiteRedirect(Page page, SPSite personalSite, SPWeb personalWeb)
	{
		MySiteRedirect(page, personalSite, personalWeb, string.Empty, IsLicenseAssignmentResponse);
	}

	internal static void MySiteRedirect(Page page, SPSite personalSite, SPWeb personalWeb, string defaultRedirect, bool isLicenseAssignmenResponse = false)
	{
		if (SPRequestParameterUtility.QueryStringEquals(HttpContext.Current.Request, "Source", "SP", StringComparison.InvariantCultureIgnoreCase))
		{
			if (SPRequestParameterUtility.QueryStringEquals(HttpContext.Current.Request, "MySiteRedirect", "AllDocuments", StringComparison.InvariantCultureIgnoreCase))
			{
				SPReliabilityMonitorBase.WriteStartTag(4585039u, "On-Premise User Accessed their MyBrary page");
				SPReliabilityMonitorBase.WriteSuccessTag(4585040u, "On-Premise User Accessed their MyBrary page");
			}
			else if (SPRequestParameterUtility.QueryStringEquals(HttpContext.Current.Request, "MySiteRedirect", "AllSites", StringComparison.InvariantCultureIgnoreCase))
			{
				SPReliabilityMonitorBase.WriteStartTag(4585041u, "On-Premise User Accessed their Sites page");
				SPReliabilityMonitorBase.WriteSuccessTag(4585042u, "On-Premise User Accessed their Sites page");
			}
		}
		else if (SPRequestParameterUtility.QueryStringEquals(HttpContext.Current.Request, "Source", "SP2010", StringComparison.InvariantCultureIgnoreCase))
		{
			SPReliabilityMonitorBase.WriteUsageTag(6930632u, "On-Premise 2010 User Accessed their MyBrary page");
		}
		UserProfile userProfile;
		if (PeopleSetup.OnlyBasicFeaturesInstalled())
		{
			userProfile = FetchUserProfile();
			if (userProfile != null)
			{
				SPReliabilityMonitorBase.WriteSuccessTag(5575617u, "MySiteRedirection - Only basic features are installed.");
				ULS.PerfmonIncrement(PCID.PersonalSite_RedirectSuccessCount, 1L);
				page.Response.Redirect(userProfile.PublicUrl.ToString());
			}
			return;
		}
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "Blog");
		if (!string.IsNullOrEmpty(value))
		{
			bool fOpenNewPostDialog = !string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "NewPostOnLoad"));
			SPReliabilityMonitorBase.WriteSuccessTag(5575618u, "MySiteRedirection - Will create or redirect to blog.");
			ULS.PerfmonIncrement(PCID.PersonalSite_RedirectSuccessCount, 1L);
			CreateOrRedirectToBlog(fOpenNewPostDialog);
			return;
		}
		PersonalSpaceRedirect.RedirectToGlobalPrivatePage();
		userProfile = FetchUserProfile();
		if (userProfile == null)
		{
			return;
		}
		SPSite sPSite = null;
		try
		{
			sPSite = personalSite;
			if (!string.IsNullOrWhiteSpace(SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "MountSiteId")))
			{
				if (sPSite != null)
				{
					SPReliabilityMonitorBase.WriteUsageTag(5857487u, "CreateMountPoint from MySite.aspx, personal site exists");
				}
				else
				{
					SPReliabilityMonitorBase.WriteUsageTag(5857488u, "CreateMountPoint from MySite.aspx, personal site doesn not exist");
				}
			}
			if (sPSite != null)
			{
				string redirectFromProfile = GetRedirectFromProfile(userProfile, personalWeb, defaultRedirect);
				if (!string.IsNullOrEmpty(redirectFromProfile))
				{
					SPReliabilityMonitorBase.WriteSuccessTag(5575619u, "MySiteRedirection - Redirecting to existing site.");
					ULS.PerfmonIncrement(PCID.PersonalSite_RedirectSuccessCount, 1L);
					if (SPUtility.IsCompatibilityLevel15Up && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.NoForcedMDSTransition))
					{
						SPUtility.Redirect(redirectFromProfile, SPRedirectFlags.Trusted | SPRedirectFlags.RetainUrlHash, HttpContext.Current);
						return;
					}
					redirectFromProfile = DeltaPage.ConvertRegularURLtoMDSURL(personalWeb, redirectFromProfile);
					SPUtility.Redirect(redirectFromProfile, SPRedirectFlags.Trusted | SPRedirectFlags.RetainUrlHash | SPRedirectFlags.ForceNonMDSRedirect, HttpContext.Current);
					return;
				}
			}
			string url = SPControl.GetContextWeb(HttpContext.Current).Url;
			string mySiteHostUrl = userProfile.UserProfileManager.MySiteHostUrl;
			if (!SiteContext.IsMySiteUrl(url, mySiteHostUrl) && !string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(page.Request, "Redirect")))
			{
				string url2 = PersonalSpaceGlobal.EnsureTrailingSlash(mySiteHostUrl) + "_layouts/MySite.aspx";
				SPReliabilityMonitorBase.WriteSuccessTag(5575620u, "MySiteRedirection - Redirecting to my site host.");
				ULS.PerfmonIncrement(PCID.PersonalSite_RedirectSuccessCount, 1L);
				page.Response.Redirect(url2);
				return;
			}
			if (!isLicenseAssignmenResponse && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ODBLicenseAutoAssignment) && (SPRequestParameterUtility.TryGetValue<string>(HttpContext.Current.Request, "MySiteRedirect") == "AllDocuments" || defaultRedirect == "AllDocuments") && MySiteUserControlHelpers.ShouldRedirectToOneDriveLicenseAssignmentPage(HttpContext.Current, SPContext.Current))
			{
				MySiteUserControlHelpers.RedirectToOneDriveLicenseAssignmentPage();
			}
			SPSite sPSite2 = new SPSite(mySiteHostUrl);
			int defaultCompatibilityLevel = SPUtility.GetDefaultCompatibilityLevel(sPSite2.WebApplication, sPSite2.SiteSubscription);
			if (defaultCompatibilityLevel >= 15 && sPSite2.CompatibilityLevel >= 15)
			{
				SPReliabilityMonitorBase.WriteSuccessTag(5575621u, "MySiteRedirection - Host compatibility and default compatibility levels are > 15.");
				ULS.PerfmonIncrement(PCID.PersonalSite_RedirectSuccessCount, 1L);
				SPReliabilityMonitorBase.WriteStartTag(5256843u, "User redirected to MyBraryFirstRun.aspx from Suite Nav");
				SPReliabilityMonitorBase.WriteSuccessTag(5256844u, "User redirected to MyBraryFirstRun.aspx from Suite Nav");
				string text = SPUrlUtility.CombineUrl(mySiteHostUrl, SPUrlUtility.CombineUrl(SPUtility.RELATIVE_LAYOUTS_LATESTVERSION, "MyBraryFirstRun.aspx"));
				if (isLicenseAssignmenResponse)
				{
					text = UrlUtility.SafeAppendQueryStringParameter(text, "CheckLicenseInAD", "1");
				}
				SPUtility.Redirect(text, SPRedirectFlags.Default, HttpContext.Current);
				return;
			}
			SPCompatibilityRange effectiveCompatibilityRange = SPTenantAdmin.GetEffectiveCompatibilityRange(sPSite2.WebApplication, sPSite2.SiteSubscription);
			if (sPSite2.CompatibilityLevel < effectiveCompatibilityRange.MinCompatibilityLevel)
			{
				string valueToEncode = 4705.ToString(CultureInfo.InvariantCulture);
				ULS.SendTraceTag(4761298u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error: Cannot create personal site. Required compatibility level {0} is higher than host {1} compatibility level.", effectiveCompatibilityRange.MinCompatibilityLevel, sPSite2.Url);
				string url3 = "MySite.aspx?" + SPHttpUtility.UrlKeyValueEncode("Error", valueToEncode);
				SPReliabilityMonitorBase.WriteFailureTag(5575622u, string.Format(CultureInfo.InvariantCulture, "MySiteRedirection - Failed. Required compatibility level {0} is higher than host {1} compatibility level.", new object[2] { effectiveCompatibilityRange.MinCompatibilityLevel, sPSite2.Url }));
				ULS.PerfmonIncrement(PCID.PersonalSite_RedirectFailureCount, 1L);
				page.Response.Redirect(url3);
			}
		}
		finally
		{
			sPSite?.Close();
		}
	}

	private static UserProfile FetchUserProfile()
	{
		try
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			return profileLoader.GetUserProfile();
		}
		catch (Exception ex)
		{
			SPReliabilityMonitorBase.WriteFailureTag(5575623u, string.Format(CultureInfo.InvariantCulture, "MySiteRedirection - Failed. User Profile loading error: {0}.", new object[1] { ex }));
			ULS.PerfmonIncrement(PCID.PersonalSite_RedirectFailureCount, 1L);
			ULS.SendTraceTag(4235987u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "User Profile loading error: {0}.", ex);
			return null;
		}
	}

	internal static void CreateOrRedirectToBlog(bool fOpenNewPostDialog)
	{
		UserProfile userProfile = FetchUserProfile();
		if (userProfile == null)
		{
			return;
		}
		SPSite site = null;
		bool allowUnsafeUpdates = false;
		bool allowUnsafeUpdates2 = false;
		try
		{
			site = userProfile.PersonalSite;
			if (site == null)
			{
				return;
			}
			allowUnsafeUpdates = site.AllowUnsafeUpdates;
			allowUnsafeUpdates2 = site.RootWeb.AllowUnsafeUpdates;
			string text = site.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
			Guid empty = Guid.Empty;
			if (!string.IsNullOrEmpty(text))
			{
				empty = new Guid(text);
				try
				{
					using SPWeb sPWeb = site.OpenWeb(empty);
					string text2 = ServerApplication.GetMappedUrl(sPWeb.Url);
					if (fOpenNewPostDialog)
					{
						text2 = UrlUtility.SafeAppendQueryStringParameter(text2, "NewPostOnLoad", "1");
					}
					SPUtility.Redirect(text2, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
					return;
				}
				catch (FileNotFoundException)
				{
					Helpers.RunWithAllowUnsafeUpdates(site.RootWeb, delegate(SPWeb web)
					{
						web.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"] = null;
						web.Update();
					});
				}
			}
			site.AllowUnsafeUpdates = true;
			site.RootWeb.AllowUnsafeUpdates = true;
			site.Features.Add(new Guid("863DA2AC-3873-4930-8498-752886210911"), force: true);
			text = site.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
			if (!string.IsNullOrEmpty(text))
			{
				empty = new Guid(text);
				using SPWeb sPWeb2 = site.OpenWeb(empty);
				Helpers.RunWithAllowUnsafeUpdates(sPWeb2, delegate(SPWeb blogWeb)
				{
					blogWeb.ASPXPageIndexMode = WebASPXPageIndexMode.Always;
					if (site.CompatibilityLevel < 15)
					{
						Guid featureId = new Guid("6ADFF05C-D581-4c05-A6B9-920F15EC6FD9");
						blogWeb.Features.Add(featureId, force: true);
					}
					blogWeb.Update();
				});
				string text3 = ServerApplication.GetMappedUrl(sPWeb2.Url);
				if (fOpenNewPostDialog)
				{
					text3 = UrlUtility.SafeAppendQueryStringParameter(text3, "NewPostOnLoad", "1");
				}
				SPUtility.Redirect(text3, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				return;
			}
			int num = 7221;
			using (SPWeb sPWeb3 = site.AllWebs["Blog"])
			{
				if (sPWeb3 != null && sPWeb3.Exists)
				{
					num = 7222;
				}
			}
			string url = "MySite.aspx?" + SPHttpUtility.UrlKeyValueEncode("Error", num.ToString(CultureInfo.InvariantCulture));
			SPUtility.Redirect(url, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		finally
		{
			if (site != null)
			{
				site.RootWeb.AllowUnsafeUpdates = allowUnsafeUpdates2;
				site.AllowUnsafeUpdates = allowUnsafeUpdates;
				site.Close();
			}
		}
	}

	private static string GetRedirectFromProfile(UserProfile profile, SPWeb personalWeb, string defaultRedirect)
	{
		if (profile == null || personalWeb == null)
		{
			return null;
		}
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "MySiteRedirect");
		value = GetRedirectFromQSP(profile, personalWeb, string.IsNullOrEmpty(value) ? defaultRedirect : value);
		if (value == null)
		{
			value = ServerApplication.GetMappedUrl(personalWeb.Site.Url);
		}
		return value;
	}

	public static string GetRedirectFromQSP(UserProfile profile, SPWeb personalWeb, string strRedirectQSP)
	{
		Uri uri = null;
		string text = null;
		MySiteFirstRunStatus mySiteFirstRunExperience = (MySiteFirstRunStatus)profile.MySiteFirstRunExperience;
		switch (strRedirectQSP)
		{
		case "AllDocuments":
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SendPreProvUsersToFirstRun) && !mySiteFirstRunExperience.HasFlag(MySiteFirstRunStatus.TaskVideo) && !mySiteFirstRunExperience.HasFlag(MySiteFirstRunStatus.ExperiencedUser))
			{
				SPReliabilityMonitorBase.WriteUsageTag(5855444u, "Pre-Prov user sent to FRE page");
				text = SPUrlUtility.CombineUrl(profile.UserProfileManager.MySiteHostUrl, SPUrlUtility.CombineUrl(SPUtility.RELATIVE_LAYOUTS_LATESTVERSION, "MyBraryFirstRun.aspx"));
				break;
			}
			if (!mySiteFirstRunExperience.HasFlag(MySiteFirstRunStatus.TaskVideo) && !mySiteFirstRunExperience.HasFlag(MySiteFirstRunStatus.ExperiencedUser))
			{
				SPReliabilityMonitorBase.WriteUsageTag(5855445u, "Pre-Prov user not sent to FRE page");
			}
			text = MySiteDocumentLibraryUtil.GetMySiteDocumentLibraryFullUrl(personalWeb);
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AddToOneDrive))
			{
				text = AppendMountQueryParameters(text);
			}
			break;
		case "LocalDocuments":
			text = MySiteDocumentLibraryUtil.GetMySiteDocumentLibraryFullUrl(personalWeb);
			break;
		case "SharedDocuments":
		{
			if (personalWeb == null)
			{
				break;
			}
			SPList mySiteDocumentLibrary = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(personalWeb);
			if (mySiteDocumentLibrary != null)
			{
				SPView sharedWithMeView = MySiteDocumentLibraryUtil.GetSharedWithMeView(mySiteDocumentLibrary);
				if (sharedWithMeView != null)
				{
					text = personalWeb.Site.MakeFullUrl(sharedWithMeView.ServerRelativeUrl);
				}
			}
			break;
		}
		case "RecentDocuments":
			if (personalWeb != null)
			{
				string additionalNodes2 = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "RecentDocuments.aspx");
				text = SPUrlUtility.CombineUrl(personalWeb.Url, additionalNodes2);
			}
			break;
		case "GroupDocuments":
			if (personalWeb != null)
			{
				string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "GroupId");
				string value2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "GroupSiteUrl");
				string additionalNodes = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "GroupDocuments.aspx");
				text = SPUrlUtility.CombineUrl(personalWeb.Url, additionalNodes);
				text = UrlUtility.SafeAppendQueryStringParameter(text, "GroupId", value);
				text = UrlUtility.SafeAppendQueryStringParameter(text, "GroupSiteUrl", value2);
			}
			break;
		case "AllTasks":
			if (personalWeb != null)
			{
				text = SPUrlUtility.CombineUrl(personalWeb.Url, "AllTasks.aspx");
			}
			break;
		case "FollowedDocuments":
		case "FollowedContent":
			if (profile != null && (uri = profile.FollowedContent.GetFollowedDocumentsUrl(personalWeb)) != null)
			{
				text = uri.AbsoluteUri;
			}
			break;
		case "AllSites":
			text = MySiteUtil.GetGlobalMySiteFollowedSitesUrl(profile, personalWeb);
			break;
		case "LocalSites":
			text = MySiteUtil.GetMySiteFollowedSitesUrl(profile, personalWeb);
			break;
		case "SiteFolders":
			if (personalWeb != null)
			{
				text = SPUrlUtility.CombineUrl(personalWeb.Url, "/Social/SitesDocuments.aspx");
			}
			break;
		case "AdminRecycleBin":
			if (personalWeb != null)
			{
				string strUrl = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "AdminRecycleBin.aspx");
				strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "mysite", "1");
				text = SPUrlUtility.CombineUrl(personalWeb.Url, strUrl);
			}
			break;
		}
		return text;
	}

	private void ConfigurePageForMLSDialog(SPLanguageCollection languages)
	{
		InputForm1.Visible = true;
		ImageProgress.Visible = false;
		TextProgress.Visible = false;
		btnOK.Click += btnOK_Click;
		if (Page.IsPostBack)
		{
			return;
		}
		foreach (SPLanguage language in languages)
		{
			ddlLanguages.Items.Add(new ListItem(language.DisplayName, language.LCID.ToString(CultureInfo.InvariantCulture)));
		}
		ddlLanguages.SelectedValue = SPContext.Current.Web.Language.ToString(CultureInfo.InvariantCulture);
	}

	private static string AppendMountQueryParameters(string strUrl)
	{
		string text = strUrl;
		if (!string.IsNullOrWhiteSpace(strUrl))
		{
			string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "MountSiteId");
			string value2 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "MountWebId");
			string value3 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "MountItemUniqueId");
			string value4 = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "MountItemTitle");
			if (!string.IsNullOrWhiteSpace(value) && !string.IsNullOrWhiteSpace(value2) && !string.IsNullOrWhiteSpace(value3) && !string.IsNullOrWhiteSpace(value4))
			{
				text = UrlUtility.SafeAppendQueryStringParameter(text, "MountSiteId", value);
				text = UrlUtility.SafeAppendQueryStringParameter(text, "MountWebId", value2);
				text = UrlUtility.SafeAppendQueryStringParameter(text, "MountItemUniqueId", value3);
				text = UrlUtility.SafeAppendQueryStringParameter(text, "MountItemTitle", value4);
			}
		}
		return text;
	}

	public string CreateMySite(string desiredLanguage)
	{
		int num = -1;
		string text = string.Empty;
		UserProfile userProfile = null;
		try
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			userProfile = profileLoader.GetUserProfile();
			text = (string)userProfile["AccountName"].Value;
			if (!string.IsNullOrEmpty(desiredLanguage))
			{
				userProfile.CreatePersonalSite(int.Parse(desiredLanguage, CultureInfo.InvariantCulture));
			}
			else
			{
				userProfile.CreatePersonalSite();
			}
		}
		catch (PersonalSiteNamingConflictException)
		{
			num = 4709;
		}
		catch (PersonalSiteCreateConfigurationException ex2)
		{
			num = ex2.Error switch
			{
				PersonalSiteCreateConfigurationException.ErrorType.SelfServiceSiteCreationNotEnabled => 8314, 
				PersonalSiteCreateConfigurationException.ErrorType.ManagedPathNotExist => 4710, 
				PersonalSiteCreateConfigurationException.ErrorType.LanguageNotInstalled => 4713, 
				_ => 4706, 
			};
		}
		catch (PersonalSiteCreateException)
		{
			num = 4704;
		}
		catch (PersonalSitePartialCreateException)
		{
			num = 4706;
		}
		catch (UnauthorizedAccessException)
		{
			num = 4712;
		}
		catch (PersonalSiteExistsException)
		{
		}
		catch (UpdateReadOnlyDatabaseException)
		{
			num = 2099;
		}
		catch (Exception ex8)
		{
			num = 4704;
			ULS.SendTraceTag(929593456u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Personal Site: Unknown exception fell through ({0}): {1}.", text, ex8.Message);
			HiddenErrorField.Value = ex8.ToString();
		}
		string text2 = null;
		if (num == -1 && userProfile != null)
		{
			return GetRedirectFromProfile(userProfile, base.PersonalWeb, string.Empty);
		}
		string valueToEncode = "";
		if (num > -1)
		{
			valueToEncode = num.ToString(CultureInfo.InvariantCulture);
		}
		return "MySite.aspx?" + SPHttpUtility.UrlKeyValueEncode("Error", valueToEncode);
	}

	protected void btnOK_Click(object sender, EventArgs e)
	{
		string valueToEncode = ((!string.IsNullOrEmpty(ddlLanguages.SelectedItem.Value)) ? ddlLanguages.SelectedItem.Value : string.Empty);
		string url = ResourceFilePath.LayoutsPageUrlWithSubWeb("MySite.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("Lang", valueToEncode);
		SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
	}
}
