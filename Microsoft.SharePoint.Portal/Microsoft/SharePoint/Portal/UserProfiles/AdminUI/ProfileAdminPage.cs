using System;
using System.Collections;
using System.Security.Permissions;
using System.Text;
using System.Web;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ProfileAdminPage : LayoutsPageBase
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected StringValue PageTitle1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected StringValue PageHeader1;

	internal ICollection m_userSubtypeCollection;

	internal ICollection m_orgSubtypeCollection;

	internal static string ManageUserProfileServiceApplicationPage => "ManageUserProfileServiceApplication.aspx?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", CurrentApplication.Id.ToString());

	internal static string ProfileSyncRunningErrorMessage => StringResourceManager.GetString(LocStringId.ProfileAdmin_CannotNavigate_ProfileSyncRunning);

	internal static string ProfileSyncExternalErrorMessage => StringResourceManager.GetString(LocStringId.ProfileAdmin_CannotNavigate_ProfileSyncExternal);

	internal static string ProfileSyncNotRunningErrorMessage => StringResourceManager.GetString(LocStringId.ProfileAdmin_CannotNavigate_ProfileSyncServiceNotRunning);

	internal static string NoILMUsedErrorMessage => StringResourceManager.GetString(LocStringId.ProfileAdmin_NoInternalILM_Text);

	internal static UserProfileApplication CurrentApplication
	{
		get
		{
			UserProfileApplication userProfileApplication = null;
			Guid? value = SPRequestParameterUtility.GetValue<Guid?>(HttpContext.Current.Request, "ApplicationID");
			Microsoft.Office.Server.Administration.UserProfileService value2 = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
			if (null != value2 && value.HasValue)
			{
				foreach (UserProfileApplication application in value2.Applications)
				{
					if (value.Value == application.Id)
					{
						userProfileApplication = application;
						break;
					}
				}
			}
			if (userProfileApplication == null)
			{
				throw new UserProfileApplicationNotAvailableException();
			}
			return userProfileApplication;
		}
	}

	internal static UserProfileApplicationProxy CurrentApplicationProxy
	{
		get
		{
			UserProfileApplicationProxy userProfileApplicationProxy = null;
			userProfileApplicationProxy = ((!IsTenantAdmin) ? UserProfileApplicationProxy.GetProxy(CurrentApplication) : UserProfileApplicationProxy.GetProxy(SPServiceContext.Current));
			if (userProfileApplicationProxy == null)
			{
				throw new UserProfileApplicationNotAvailableException(StringResourceManager.GetString(LocStringId.UserProfileApp_NoConnectionError));
			}
			return userProfileApplicationProxy;
		}
	}

	internal static Guid CurrentPartitionId
	{
		get
		{
			Guid subscriptionID = SPServiceContext.Current.SiteSubscriptionId;
			return CurrentApplicationProxy.GetRawPartitionID(subscriptionID);
		}
	}

	internal static SPServiceContext CurrentApplicationServiceContext
	{
		get
		{
			Guid currentPartitionId = CurrentPartitionId;
			SPSiteSubscriptionIdentifier siteSubscriptionId = ((currentPartitionId != SPServiceApplicationUtilities.DefaultPartitionId) ? new SPSiteSubscriptionIdentifier(currentPartitionId) : SPSiteSubscriptionIdentifier.Default);
			return SPServiceContext.GetContext(CurrentApplicationProxy.ServiceApplicationProxyGroup, siteSubscriptionId);
		}
	}

	internal static UserProfileManager CurrentUserProfileManager => new UserProfileManager(CurrentApplicationProxy, CurrentPartitionId);

	internal static AudienceManager CurrentAudienceManager => new AudienceManager(CurrentApplicationProxy, CurrentPartitionId);

	internal static SiteContext CurrentSiteContext => new SiteContext(CurrentApplicationProxy);

	internal static bool IsTenantAdmin => SPContext.Current.Site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ProfileAdminPage()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (IsTenantAdmin && CurrentApplicationProxy.IsHosted && !CurrentApplicationProxy.PartitionIDs.Contains(CurrentPartitionId))
		{
			AdminCheck.RedirectToAccessDeniedPage();
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (CheckForProfileSynchronizationRunning() || CheckForExternalProfileSynchronization() || CheckForSyncServiceRunning() || CheckForNoILMUsed())
		{
			string key = "__checkprofilesynchronizationstateandnavigate__";
			if (!SPPageContentManager.IsClientScriptBlockRegistered(this, key))
			{
				SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key, _CheckProfileSynchronizationStateAndNavigateJS());
			}
		}
	}

	private string _CheckProfileSynchronizationStateAndNavigateJS()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		string text = null;
		if (CheckForProfileSynchronizationRunning() && IsProfileSynchronizationRunning())
		{
			text = ProfileSyncRunningErrorMessage;
		}
		else if (CheckForExternalProfileSynchronization() && IsProfileSynchronizationExternal())
		{
			text = ProfileSyncExternalErrorMessage;
		}
		else if (CheckForNoILMUsed() && IsNoILMUsed())
		{
			text = NoILMUsedErrorMessage;
		}
		else if (CheckForSyncServiceRunning() && !IsSynchronizationServiceRunning())
		{
			text = ProfileSyncNotRunningErrorMessage;
		}
		stringBuilder.AppendLine("\r\n                        function DoCheckProfileSynchronizationState()\r\n                        {");
		if (text != null)
		{
			stringBuilder.Append("                            alert(\"");
			stringBuilder.Append(text);
			stringBuilder.AppendLine("\");");
			stringBuilder.Append("                            window.location = \"");
			stringBuilder.Append(ManageUserProfileServiceApplicationPage);
			stringBuilder.Append("\";");
		}
		stringBuilder.Append("\r\n                        }\r\n\r\n                        DoCheckProfileSynchronizationState();\r\n                     ");
		return stringBuilder.ToString();
	}

	protected virtual bool CheckForProfileSynchronizationRunning()
	{
		return false;
	}

	protected virtual bool CheckForExternalProfileSynchronization()
	{
		return false;
	}

	protected virtual bool CheckForSyncServiceRunning()
	{
		return false;
	}

	protected virtual bool CheckForNoILMUsed()
	{
		return false;
	}

	internal static bool IsProfileSynchronizationRunning()
	{
		UserProfileApplicationProxy currentApplicationProxy = CurrentApplicationProxy;
		if (currentApplicationProxy == null)
		{
			return false;
		}
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			return new UserProfileConfigManager(currentApplicationProxy, CurrentPartitionId)?.IsSynchronizationRunning() ?? false;
		}
	}

	internal static bool IsProfileSynchronizationExternal()
	{
		return CurrentApplicationProxy.IsUpscaleILMUsed;
	}

	internal static bool IsSynchronizationServiceRunning()
	{
		ProfileSynchronizationServiceInstance iLMService = CurrentApplication.GetILMService();
		if (iLMService != null && iLMService.Status == SPObjectStatus.Online)
		{
			return true;
		}
		return false;
	}

	internal static bool IsNoILMUsed()
	{
		return CurrentApplicationProxy.NoILMUsed;
	}

	internal void _FillSubtypeCollections()
	{
		UserProfileApplicationProxy currentApplicationProxy = CurrentApplicationProxy;
		ProfileSubtypeManager profileSubtypeManager = ProfileSubtypeManager.Get(currentApplicationProxy, CurrentPartitionId);
		if (profileSubtypeManager != null)
		{
			m_userSubtypeCollection = profileSubtypeManager.GetSubtypesForProfileType(ProfileType.User);
			m_orgSubtypeCollection = profileSubtypeManager.GetSubtypesForProfileType(ProfileType.Organization);
		}
	}

	internal static void RedirectToManageUserProfileServiceApplicationPage()
	{
		RedirectToManageUserProfileServiceApplicationPage(useSource: false);
	}

	internal static void RedirectToManageUserProfileServiceApplicationPage(bool useSource)
	{
		string strFileName = AppendApplicationIdToUri("ManageUserProfileServiceApplication.aspx?");
		if (useSource)
		{
			SPUtility.Redirect(ResourceFilePath.LayoutsPageUrlWithSubWebAndTenantCheck(strFileName), SPRedirectFlags.UseSource | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		else
		{
			SPUtility.Redirect(ResourceFilePath.LayoutsPageUrlWithSubWebAndTenantCheck(strFileName), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	internal static string AppendApplicationIdToUri(string uri)
	{
		if (IsTenantAdmin)
		{
			return uri;
		}
		uri = ((!uri.Contains("?")) ? (uri + "?") : (uri + "&"));
		return uri + SPHttpUtility.UrlKeyValueEncode("ApplicationID", CurrentApplication.Id.ToString());
	}
}
