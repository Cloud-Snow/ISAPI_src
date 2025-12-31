using System;
using System.Collections.Generic;
using System.Globalization;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

public class MyBraryFirstRun : PersonalAdminPage
{
	protected Literal MyBraryFirstRun_WaitText;

	protected Literal MyBraryFirstRun_PageTitle;

	protected Literal MyBraryFirstRun_PageTitleInTitleArea;

	protected MySitePersonalSiteUpgradeOnNavigationWebPart MyBraryFirstRun_PersonalSiteCreationWebPart;

	private bool _isFirstVisit;

	private bool _personalSiteCreated;

	private bool _isUpaReadOnly;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		UserProfile ownerProfile = base.MyProfile;
		SPWeb web = SPContext.Current.Web;
		if (ownerProfile == null)
		{
			return;
		}
		_personalSiteCreated = ownerProfile.PersonalSiteInstantiationState == PersonalSiteInstantiationState.Created;
		MySiteFirstRunStatus mySiteFirstRunExperience = (MySiteFirstRunStatus)ownerProfile.MySiteFirstRunExperience;
		if (ShouldRedirect(ownerProfile, mySiteFirstRunExperience))
		{
			SPUtility.Redirect(MySiteDocumentLibraryUtil.GetMySiteDocumentLibraryFullUrl(base.PersonalWeb), SPRedirectFlags.Default, HttpContext.Current);
		}
		else
		{
			if (mySiteFirstRunExperience.HasFlag(MySiteFirstRunStatus.TaskVideo))
			{
				return;
			}
			_isFirstVisit = true;
			Helpers.RunWithAllowUnsafeUpdates(web, delegate
			{
				ownerProfile.MySiteFirstRunExperience |= 4;
				try
				{
					ownerProfile.Commit();
				}
				catch (UpdateReadOnlyDatabaseException)
				{
					ULS.SendTraceTag(6571100u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Couldn't update UserProfile to mark them as having seen the First-Run Experience. UPA is read-only.");
					_isUpaReadOnly = true;
				}
			});
		}
	}

	private bool ShouldRedirect(UserProfile profile, MySiteFirstRunStatus status)
	{
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "FirstRunStage");
		if (string.IsNullOrEmpty(value))
		{
			if (status.HasFlag(MySiteFirstRunStatus.TaskVideo))
			{
				return profile.PersonalSite != null;
			}
			return false;
		}
		return false;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		ScriptLink.RegisterOnDemand(Page, "sp.userprofiles.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.MySiteCommon.js", localizable: false);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPReliabilityMonitorBase.WriteStartTag(4585043u, "Mybrary First-Run Video Shown");
		Literal myBraryFirstRun_PageTitle = MyBraryFirstRun_PageTitle;
		checked
		{
			string text = (MyBraryFirstRun_PageTitleInTitleArea.Text = HttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,MyBraryFirstRun_PageTitle", null, (uint)CultureInfo.CurrentUICulture.LCID)));
			myBraryFirstRun_PageTitle.Text = text;
			if (base.MyProfile == null || _isUpaReadOnly)
			{
				MyBraryFirstRun_WaitText.Text = HttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,MySiteSyncProv_NoDatabaseAvailableErrorText", null, (uint)CultureInfo.CurrentUICulture.LCID));
			}
			else if (!_personalSiteCreated)
			{
				MyBraryFirstRun_WaitText.Text = HttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,MySiteSyncProv_WaitText", null, (uint)CultureInfo.CurrentUICulture.LCID));
			}
			RegisterStartupScript();
			CssRegistration.Register("Themable/portal.css");
			SPReliabilityMonitorBase.WriteSuccessTag(4585045u, "Mybrary First-Run Video Shown");
		}
	}

	private void RegisterStartupScript()
	{
		string editProfileUrl = UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current);
		string value = SPContext.Current.Site.Url + "/" + SPUtility.ContextLayoutsFolder + "/changephoto.aspx?Source=" + SPHttpUtility.UrlKeyValueEncode(SPAlternateUrl.ContextUri.ToString());
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PersonalSiteCreated", _personalSiteCreated);
		dictionary.Add("PersonalSiteURL", _personalSiteCreated ? MySiteDocumentLibraryUtil.GetMySiteDocumentLibraryFullUrl(base.PersonalWeb) : string.Empty);
		dictionary.Add("IsFirstVisit", _isFirstVisit);
		dictionary.Add("SyncProvisioningWaitTime", SiteSyncProvisioningManager.GetSiteSyncProvisioningWaitTime());
		dictionary.Add("EditProfileURL", editProfileUrl);
		dictionary.Add("ChangePhotoURL", value);
		checked
		{
			dictionary.Add("LongWaitText", SPUtility.GetLocalizedString("$Resources:spscore,MySiteSyncProv_LongWaitText", null, (uint)CultureInfo.CurrentUICulture.LCID));
			dictionary.Add("ErrorText", SPUtility.GetLocalizedString("$Resources:spscore,MySiteSyncProv_ErrorText", null, (uint)CultureInfo.CurrentUICulture.LCID));
			dictionary.Add("NoDatabaseAvailableErrorText", SPUtility.GetLocalizedString("$Resources:spscore,MySiteSyncProv_NoDatabaseAvailableErrorText", null, (uint)CultureInfo.CurrentUICulture.LCID));
			ScriptLink.RegisterScriptAfterUI(this, "ProfileBrowserScriptRes.resx", localizable: false);
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			string text = javaScriptSerializer.Serialize(dictionary);
			SPPageContentManager.RegisterStartupScript(this, GetType(), "SP.UI.MySiteCommon.OneDriveFirstRunManager", "EnsureScriptFunc('SP.UI.MySiteCommon.js', 'SP.UI.MySiteCommon.OneDriveFirstRunManager', function()\r\n                {\r\n                    SP.UI.MySiteCommon.OneDriveFirstRunManager.get_current().init(" + text + ");\r\n                });");
		}
	}
}
