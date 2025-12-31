using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

internal sealed class ContentFollowingFeatureReceiver : SPFeatureReceiver
{
	private SPLog m_log;

	private SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(GetType());
			}
			return m_log;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (!(properties.Feature.Parent is SPWeb web))
		{
			return;
		}
		try
		{
			AutoFollowWeb(web);
		}
		catch (FollowedContentException ex)
		{
			if (ex.ErrorCode == 10)
			{
				ULS.SendTraceTag(2433041u, ULSCat.msoulscat_SPS_ContentFollowing, ULSTraceLevel.High, "ContentFollowingFeatureReceiver.FeatureActivated: Not allowed to follow MySiteHost or personal sites: {0}", ex.ToString());
			}
			else
			{
				ULS.SendTraceTag(2472132u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ContentFollowingFeatureReceiver.FeatureActivated: Exception thrown while trying to auto-follow the web: {0}", ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(2472133u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ContentFollowingFeatureReceiver.FeatureActivated: Exception thrown while trying to auto-follow the web: {0}", ex2.ToString());
		}
		try
		{
			SPUtility.SetEmailFollowLinkEnabled(web, enabled: true);
		}
		catch (Exception ex3)
		{
			ULS.SendExceptionTag(2422665u, ULSCat.msoulscat_SPS_UserProfiles, ex3, "ContentFollowingFeatureReceiver.FeatureActivated: Exception thrown while trying to enable follow link in email notification of the web.");
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		SPWeb sPWeb = properties.Feature.Parent as SPWeb;
		try
		{
			if (sPWeb != null)
			{
				SPUtility.SetEmailFollowLinkEnabled(sPWeb, enabled: false);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(2422667u, ULSCat.msoulscat_SPS_UserProfiles, ex, "ContentFollowingFeatureReceiver.FeatureDeactivating: Exception thrown while trying to disable follow link in email notification of the web. You may still have follow link in your email notification.");
		}
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		try
		{
			if (properties == null)
			{
				throw new ArgumentNullException("properties");
			}
			if (!(properties.Feature.Parent is SPWeb sPWeb))
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentCulture, "FeatureIsNotSiteScope"));
			}
			if (upgradeActionName.Equals("SetEmailFollowLinkEnabled", StringComparison.OrdinalIgnoreCase))
			{
				Log.InfoTag(2467843u, "Begin Do" + upgradeActionName + "() [SPWeb Url=" + sPWeb.Url + "]");
				SPUtility.SetEmailFollowLinkEnabled(sPWeb, enabled: true);
				Log.InfoTag(2467844u, "End Do" + upgradeActionName + "() [SPWeb Url=" + sPWeb.Url + "]");
			}
		}
		catch (Exception ex)
		{
			Log.InfoTag(2467845u, "ContentFollowingFeatureReceiver.FeatureUpgrading:Exception:" + ex.ToString());
		}
	}

	private static void AutoFollowWeb(SPWeb web)
	{
		SPServiceContext context = SPServiceContext.GetContext(web.Site);
		if (!UserProfileApplicationProxy.IsAvailable(context) || !UserProfileManager.IsAvailable(context) || web.Author.ID == web.Site.SystemAccount.ID || web.Author.ID != web.CurrentUser.ID)
		{
			return;
		}
		ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(context);
		if (profileLoader != null)
		{
			UserProfileManager userProfileManager = profileLoader.GetUserProfileManager();
			if (userProfileManager != null)
			{
				UserProfile userProfile = userProfileManager.GetUserProfile(web.Author.LoginName);
				SPUserToken userToken = web.Author.UserToken;
				FollowedContent followedContent = new FollowedContent(userProfile, context, userToken);
				followedContent.Follow(new Uri(web.Url), null);
				ULS.SendTraceTag(2196315u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Automatically added the SPWeb '{0}' to the Followed Sites list of user '{1}'", web.Url, web.Author.LoginName);
			}
		}
	}
}
