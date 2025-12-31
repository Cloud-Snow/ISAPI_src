using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

internal static class SPSocialUtil
{
	public static SPSiteSubscriptionIdentifier SafeGetSiteSubscriptionIdentifier(SPSiteSubscription subscription)
	{
		if (subscription == null)
		{
			return SPSiteSubscriptionIdentifier.Default;
		}
		return subscription.Id;
	}

	public static bool EnforceTenantCompatibility(SPServiceContext serviceContext, SPSite targetSite, bool throwIfIncompatible)
	{
		if (targetSite == null)
		{
			throw new ArgumentNullException("targetSite");
		}
		if (serviceContext == null)
		{
			return true;
		}
		SPSiteSubscriptionIdentifier siteSubscriptionId = serviceContext.SiteSubscriptionId;
		SPSiteSubscriptionIdentifier siteSubscription = SafeGetSiteSubscriptionIdentifier(targetSite.SiteSubscription);
		return EnforceTenantCompatibility(siteSubscriptionId, siteSubscription, throwIfIncompatible);
	}

	public static bool EnforceTenantCompatibility(SPSiteSubscriptionIdentifier siteSubscription1, SPSiteSubscriptionIdentifier siteSubscription2, bool throwIfIncompatible)
	{
		if (siteSubscription1 == null)
		{
			throw new ArgumentNullException("siteSubscription1");
		}
		if (siteSubscription2 == null)
		{
			throw new ArgumentNullException("siteSubscription2");
		}
		bool flag;
		if (siteSubscription1 != siteSubscription2)
		{
			ULS.SendTraceTag(2745358u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPSocialUtil.EnforceTenantCompatibility: {0} and {1} are not the same site subscription.", siteSubscription1, siteSubscription2);
			flag = false;
		}
		else
		{
			flag = true;
		}
		if (!flag && throwIfIncompatible)
		{
			ULS.SendTraceTag(2745359u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SPSocialUtil.EnforceTenantCompatibility: Throwing UnauthorizedAccessException due to mismatched site subscription IDs");
			throw new UnauthorizedAccessException();
		}
		return flag;
	}

	public static TOut[] ConvertArray<TIn, TOut>(IEnumerable<TIn> input, Func<TIn, TOut> converter)
	{
		if (converter == null)
		{
			throw new ArgumentNullException("converter");
		}
		return input?.Select(converter).ToArray();
	}

	public static string FormatMessage(LocStringId stringId, params object[] args)
	{
		return string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(stringId), args);
	}

	public static T InvokeWithExceptionTranslation<T>(this Microsoft.Office.Server.Social.ISocialOperationManager target, string name, Func<T> func)
	{
		try
		{
			return func();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2454750u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, target.GetType().FullName + "." + name + ": " + ex);
			TryTranslateExceptionAndThrow(ex);
			throw;
		}
	}

	public static void InvokeWithExceptionTranslation(this Microsoft.Office.Server.Social.ISocialOperationManager target, string name, Action action)
	{
		try
		{
			action();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2454751u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, target.GetType().FullName + "." + name + ": " + ex);
			TryTranslateExceptionAndThrow(ex);
			throw;
		}
	}

	private static void TryTranslateExceptionAndThrow(Exception exception)
	{
		if (exception is MicrofeedException mfException)
		{
			throw new SPSocialException(mfException);
		}
		if (exception is FollowedContentException fcException)
		{
			throw new SPSocialException(fcException);
		}
		if (exception is Microsoft.Office.Server.UserProfiles.SocialDataStoreException sdsException)
		{
			throw new SPSocialException(sdsException);
		}
		if (!(exception is ServerException ex))
		{
			return;
		}
		if (ex.ServerErrorTypeName == typeof(SPSocialException).FullName)
		{
			if (ex.ServerErrorDetails is SocialExceptionDetails details)
			{
				throw new SPSocialException(details);
			}
			throw new SPSocialException(ex.Message, (SPSocialStatusCode)ex.ServerErrorCode);
		}
		if (ex.ServerErrorTypeName == typeof(MicrofeedException).FullName)
		{
			throw new SPSocialException((SPMicrofeedStatusCode)ex.ServerErrorCode, ex.Message, ex.ServerStackTrace);
		}
		if (ex.ServerErrorTypeName == typeof(FollowedContentException).FullName)
		{
			throw new SPSocialException((FollowedContentExceptionCode)ex.ServerErrorCode, ex.Message, ex.ServerStackTrace);
		}
		if (ex.ServerErrorTypeName == typeof(Microsoft.Office.Server.UserProfiles.SocialDataStoreException).FullName)
		{
			throw new SPSocialException((SocialDataStoreExceptionCode)ex.ServerErrorCode, ex.Message, ex.ServerStackTrace);
		}
	}
}
