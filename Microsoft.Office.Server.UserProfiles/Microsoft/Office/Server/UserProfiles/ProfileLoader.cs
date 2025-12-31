using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides an alternate entry point to user profiles, instead of calling methods directly. </summary>
[ClientCallableType(ServerTypeId = "9c42543a-91b3-4902-b2fe-14ccdefb6e2b")]
[DefaultProperty("ErrorText")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:ProfileLoader runat=server></{0}:ProfileLoader>")]
public class ProfileLoader
{
	private UserProfile m_UserProfile;

	private long? m_UserProfileRecordId = null;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private bool m_bIgnoreUserPrivacy;

	private bool m_LoadFullProfile;

	private UserProfileManager m_userProfileManager;

	internal bool LoadFullProfile
	{
		get
		{
			return m_LoadFullProfile;
		}
		set
		{
			m_LoadFullProfile = value;
		}
	}

	internal Uri MySiteHostUrl
	{
		get
		{
			UserProfileManager userProfileManager = GetUserProfileManager();
			Uri result = null;
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = userProfileManager.UserProfileApplicationProxy;
			if (userProfileApplicationProxy != null)
			{
				string mySiteHostUrl = userProfileManager.MySiteHostUrl;
				if (!string.IsNullOrEmpty(mySiteHostUrl))
				{
					result = new Uri(mySiteHostUrl);
				}
			}
			return result;
		}
	}

	internal UserProfileManager UserProfileManager
	{
		get
		{
			if (m_userProfileManager == null)
			{
				m_userProfileManager = new UserProfileManager(m_UserProfileApplicationProxy, m_partitionID, m_bIgnoreUserPrivacy);
			}
			return m_userProfileManager;
		}
	}

	internal bool IsUserProfileLoaded => m_UserProfile != null;

	private ProfileLoader(SPServiceContext serviceContext, bool IgnoreUserPrivacy)
	{
		if (serviceContext == null)
		{
			throw new ArgumentNullException("serviceContext");
		}
		m_UserProfileApplicationProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		m_partitionID = rawPartitionID;
		m_bIgnoreUserPrivacy = IgnoreUserPrivacy;
	}

	private ProfileLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool IgnoreUserPrivacy)
	{
		if (userProfileApplicationProxy == null)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_bIgnoreUserPrivacy = IgnoreUserPrivacy;
	}

	private void EnsureUserProfile(bool bCreateIfNotExist, bool bPlaceHolder)
	{
		if (m_bIgnoreUserPrivacy)
		{
			m_UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles);
		}
		if (m_UserProfile == null)
		{
			UserProfileManager userProfileManager = GetUserProfileManager();
			if (LoadFullProfile && !bPlaceHolder)
			{
				m_UserProfile = userProfileManager.GetUserProfile(bCreateIfNotExist, loadFullProfile: true, loadColleagueRecordIds: true);
			}
			else
			{
				m_UserProfile = userProfileManager.GetUserProfile(bCreateIfNotExist, LoadFullProfile, loadColleagueRecordIds: false, bPlaceHolder);
			}
			m_UserProfileRecordId = m_UserProfile.RecordId;
		}
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileManager" /> object.</returns>
	public UserProfileManager GetUserProfileManager()
	{
		return UserProfileManager;
	}

	/// <summary>Gets a UserProfile object corresponding to the current user.</summary>
	/// <returns>The <see cref="F:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object corresponding to the current user.</returns>
	[ClientCallable]
	public UserProfile GetUserProfile()
	{
		return GetUserProfile(bCreateIfNotExist: true);
	}

	internal UserProfile GetUserProfile(bool bCreateIfNotExist, bool bPlaceHolder = false)
	{
		EnsureUserProfile(bCreateIfNotExist, bPlaceHolder);
		return m_UserProfile;
	}

	internal IList<string> GetUserProfileAccountNames()
	{
		UserProfileManager userProfileManager = GetUserProfileManager();
		if (userProfileManager.IsProfileAdmin)
		{
			IList<string> list = new List<string>(checked((int)userProfileManager.Count));
			{
				foreach (UserProfile item in userProfileManager)
				{
					list.Add(item.AccountName);
				}
				return list;
			}
		}
		ULS.SendTraceTag(1905419u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Must be farm admin to call GetUserProfileAccountNames");
		throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileManager_cs13"));
	}

	private void EnsureUserProfileRecordId()
	{
		if (m_bIgnoreUserPrivacy)
		{
			m_UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles);
		}
		if (!m_UserProfileRecordId.HasValue)
		{
			HttpContext current = HttpContext.Current;
			if (current != null && !current.User.Identity.IsAuthenticated)
			{
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfileGlobal_cs35"));
			}
			UserProfileManager userProfileManager = GetUserProfileManager();
			m_UserProfileRecordId = userProfileManager.GetUserProfileRecordId();
		}
	}

	internal long GetUserProfileRecordId()
	{
		EnsureUserProfileRecordId();
		return m_UserProfileRecordId.Value;
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object from the context cache.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object.</returns>
	[ClientCallable]
	public static ProfileLoader GetProfileLoader()
	{
		return GetProfileLoader(SPServiceContext.Current, IgnoreUserPrivacy: false);
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object from the context cache.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object.</returns>
	/// <param name="IgnoreUserPrivacy">Set to true to ignore the user privacy setting; otherwise, false.</param>
	public static ProfileLoader GetProfileLoader(bool IgnoreUserPrivacy)
	{
		return GetProfileLoader(SPServiceContext.Current, IgnoreUserPrivacy);
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object from the context cache.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object.</returns>
	/// <param name="serverContext">The server context that contains the source or destination contextual information.</param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public static ProfileLoader GetProfileLoader(ServerContext serverContext)
	{
		return GetProfileLoader(serverContext?.ServiceContext, IgnoreUserPrivacy: false);
	}

	public static ProfileLoader GetProfileLoader(SPServiceContext serviceContext)
	{
		return GetProfileLoader(serviceContext, IgnoreUserPrivacy: false);
	}

	internal static ProfileLoader GetProfileLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return GetProfileLoader(userProfileApplicationProxy, partitionID, IgnoreUserPrivacy: false);
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object from the context cache.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileLoader" /> object.</returns>
	/// <param name="serverContext">The server context that contains the source or destination contextual information.</param>
	/// <param name="IgnoreUserPrivacy">Set to true to ignore user privacy setting; otherwise, false.</param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public static ProfileLoader GetProfileLoader(ServerContext serverContext, bool IgnoreUserPrivacy)
	{
		return GetProfileLoader(serverContext?.ServiceContext, IgnoreUserPrivacy);
	}

	public static ProfileLoader GetProfileLoader(SPServiceContext serviceContext, bool IgnoreUserPrivacy)
	{
		string key = "__SPS_ProfileLoader_People_" + IgnoreUserPrivacy + "__";
		ProfileLoader profileLoader = null;
		if (HttpContext.Current != null)
		{
			profileLoader = (ProfileLoader)HttpContext.Current.Items[key];
		}
		if (profileLoader == null)
		{
			profileLoader = ((!(serviceContext == null)) ? new ProfileLoader(serviceContext, IgnoreUserPrivacy) : new ProfileLoader(SPServiceContext.Current, IgnoreUserPrivacy));
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items[key] = profileLoader;
			}
		}
		return profileLoader;
	}

	internal static ProfileLoader GetProfileLoader(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, bool IgnoreUserPrivacy)
	{
		string key = "__SPS_ProfileLoader_People_" + IgnoreUserPrivacy + "__";
		ProfileLoader profileLoader = null;
		if (HttpContext.Current != null)
		{
			profileLoader = (ProfileLoader)HttpContext.Current.Items[key];
		}
		if (profileLoader == null)
		{
			profileLoader = new ProfileLoader(userProfileApplicationProxy, partitionID, IgnoreUserPrivacy);
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items[key] = profileLoader;
			}
		}
		return profileLoader;
	}

	[ClientCallable]
	public IEnumerable<string> CreatePersonalSiteEnqueueBulk([ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 200)] string[] emailIDs)
	{
		return Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.CreatePersonalSiteBulkEnqueue(MySiteHostUrl, UserProfileManager, emailIDs);
	}

	[ClientCallable]
	public static UserProfile GetOwnerUserProfile()
	{
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			return null;
		}
		bool flag = false;
		SPWeb web = SPContext.Current.Web;
		ProfileLoader profileLoader = GetProfileLoader();
		profileLoader.LoadFullProfile = true;
		if (web.CurrentUser != null && !web.CurrentUser.IsSiteAdmin)
		{
			flag = true;
		}
		else
		{
			UserProfile userProfile = profileLoader.GetUserProfile();
			string text = (string)userProfile["PersonalSpace"].Value;
			text = ((text != null) ? UrlUtility.EnsureTrailingSlash(text) : string.Empty);
			if (UrlUtility.EnsureTrailingSlash(web.Site.ServerRelativeUrl).Equals(text, StringComparison.OrdinalIgnoreCase))
			{
				return userProfile;
			}
			flag = true;
		}
		if (flag)
		{
			if (web.WebTemplateId == 64)
			{
				return profileLoader.GetUserProfileManager().GetUserProfile(web.CurrentUser.LoginName);
			}
			return profileLoader.GetUserProfileManager().GetUserProfile(web.Site.OwnerLoginName);
		}
		return null;
	}
}
