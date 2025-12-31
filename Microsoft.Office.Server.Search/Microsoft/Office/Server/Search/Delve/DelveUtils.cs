using System;
using System.Net;
using System.Net.Mail;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.Office.Server.Search.Delve;

internal static class DelveUtils
{
	internal const int AvailabilityServiceErrorCode = -1;

	internal static Guid TenantId;

	internal static bool IsValidEmail(string address)
	{
		if (string.IsNullOrEmpty(address))
		{
			return false;
		}
		MailAddress mailAddress = null;
		try
		{
			mailAddress = new MailAddress(address);
		}
		catch (FormatException)
		{
		}
		return mailAddress != null;
	}

	internal static Microsoft.Office.Server.Search.Delve.UserProfileStatus TryLoadCurrentUserProfile(out UserProfile userProfile)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveUtils-TryLoadCurrentUserProfile", TaggingUtilities.ReserveTag(8261717u), TaggingUtilities.ReserveTag(8261718u), TaggingUtilities.ReserveTag(8261719u));
		userProfile = null;
		try
		{
			userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		}
		catch (UserNotFoundException ex)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8261720u), ex);
			return Microsoft.Office.Server.Search.Delve.UserProfileStatus.UserNotFound;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(8261721u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unable to load user profile for current user: {0}", ex2);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261722u), ex2);
			return Microsoft.Office.Server.Search.Delve.UserProfileStatus.UnexpectedFailure;
		}
		sPReliabilityMonitor.Success();
		return Microsoft.Office.Server.Search.Delve.UserProfileStatus.Success;
	}

	internal static bool TryGetAadObjectId(UserProfile userProfile, out Guid aadObjectId)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveUtils-TryGetAadObjectId", TaggingUtilities.ReserveTag(8738766u), TaggingUtilities.ReserveTag(8738767u), TaggingUtilities.ReserveTag(8738768u));
		ProfileValueCollectionBase profileValueCollectionBase = null;
		try
		{
			profileValueCollectionBase = userProfile.GetProfileValueCollection("msOnline-ObjectId");
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(0u, $"Exception while getting MSOnlineObjectId value from current user profile: {ex}");
			ULS.SendTraceTag(8738769u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Exception while getting MSOnlineObjectId value from current user profile: {0}", ex);
		}
		aadObjectId = Guid.Empty;
		if (profileValueCollectionBase != null && profileValueCollectionBase.Count > 0 && profileValueCollectionBase[0] != null)
		{
			aadObjectId = (Guid)profileValueCollectionBase[0];
		}
		else
		{
			ULS.SendTraceTag(8738770u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "No value of MSOnlineObjectId in current user profile: {0}");
		}
		if (!aadObjectId.Equals(Guid.Empty))
		{
			sPReliabilityMonitor.Success();
			return true;
		}
		sPReliabilityMonitor.UnexpectedFailure(0u, "MSOnlineObjectId property is an empty guid");
		return false;
	}

	internal static string GetUserName()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveUtils-GetUserName", TaggingUtilities.ReserveTag(8261723u), TaggingUtilities.ReserveTag(8261724u), TaggingUtilities.ReserveTag(8261725u));
		string text = string.Empty;
		try
		{
			text = SPContext.Current.Web.CurrentUser.Email;
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveUserNameFromProfile))
			{
				text = UserProfile.GetUserName(SPContext.Current.Web.CurrentUser.LoginName);
			}
			else
			{
				SPClaimProviderManager local = SPClaimProviderManager.Local;
				if (local != null)
				{
					text = local.DecodeClaim(SPContext.Current.Web.CurrentUser.LoginName).Value;
				}
				else
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8746322u), "DelveUtils-GetUserName : ClaimProviderManager is null");
				}
			}
			if (!IsValidEmail(text))
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8746323u), "DelveUtils-GetUserName : Username is not in vaild email format");
			}
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261726u), ex);
			return text;
		}
		sPReliabilityMonitor.Success();
		return text;
	}

	internal static async Task<int> QueryForServiceAvailabilityAsync(Microsoft.Office.Server.Search.DelveApi.MiddleTierApi middleTierApi)
	{
		int serviceAvailability;
		using (SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveMeAspx-QueryForServiceAvailabilityAsync", TaggingUtilities.ReserveTag(8261727u), TaggingUtilities.ReserveTag(8261728u), TaggingUtilities.ReserveTag(8261729u)))
		{
			Guid mainThreadCorrelationId = ULS.CorrelationGet();
			if (middleTierApi == null)
			{
				ULS.SendTraceTag(8261730u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "QueryForServiceAvailabilityAsync: Failed to check Delve ServiceAvailability. MiddleTierApi was null.");
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261731u), "QueryForServiceAvailabilityAsync: Failed to check Delve ServiceAvailability. MiddleTierApi was null.");
				return -1;
			}
			try
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability apiResult = null;
				try
				{
					apiResult = await middleTierApi.GetDelveAvailabilityStatus();
				}
				finally
				{
					ULS.CorrelationCloseExistingAndStartNew(mainThreadCorrelationId);
				}
				if (apiResult == null)
				{
					ULS.SendTraceTag(8261760u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "UserServiceAvailability from IsDelveEnabled is null");
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261761u), "UserServiceAvailability from IsDelveEnabled is null");
					return -1;
				}
				serviceAvailability = apiResult.Status;
				ULS.SendTraceTag(8261762u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Received UserServiceAvailability from IsDelveEnabled");
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8261763u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "QueryForServiceAvailabilityAsync: " + ex.ToString());
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261764u), ex);
				return -1;
			}
			monitor.Success();
		}
		return serviceAvailability;
	}

	internal static HttpWebRequest PrefetchServiceAvailability()
	{
		HttpWebRequest httpWebRequest = null;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveMeAspx-PrefetchServiceAvailability", TaggingUtilities.ReserveTag(8777827u), TaggingUtilities.ReserveTag(8777856u), TaggingUtilities.ReserveTag(8777857u));
		try
		{
			SPServiceContext current = SPServiceContext.Current;
			if (current != null)
			{
				TenantId = current.SiteSubscriptionId.Id;
			}
			Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource delveAvailabilityDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource();
			if (delveAvailabilityDataSource.CheckFlightAndTenantOptOutStatus())
			{
				Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.AadGraphQueryExecutor aadGraphQueryExecutor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.AadGraphQueryExecutor(new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient(), new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.SharePointOmUtilities());
				httpWebRequest = aadGraphQueryExecutor.GetUserProfileWebRequest();
			}
			if (httpWebRequest == null)
			{
				ULS.SendTraceTag(8777858u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Result from PrefetchServiceAvailability is null");
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8777859u), "Result from PrefetchServiceAvailability is null");
				return null;
			}
			ULS.SendTraceTag(8777860u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Received result from PrefetchServiceAvailability");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8777861u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "PrefetchServiceAvailability: " + ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8777862u), ex);
			return null;
		}
		sPReliabilityMonitor.Success();
		return httpWebRequest;
	}

	internal static async Task<Tuple<bool, Guid>> FetchServiceAvailabilityAsync(HttpWebRequest aadHttpWebRequest)
	{
		Tuple<bool, Guid> apiResult;
		using (SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveUtils-FetchServiceAvailabilityAsync", TaggingUtilities.ReserveTag(8777863u), TaggingUtilities.ReserveTag(8777864u), TaggingUtilities.ReserveTag(8777865u)))
		{
			Guid mainThreadCorrelationId = ULS.CorrelationGet();
			try
			{
				int num = default(int);
				_ = num;
				_ = 0;
				try
				{
					Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource delveAvailabilityDataSource = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveAvailabilityDataSource();
					apiResult = await delveAvailabilityDataSource.GetLicenseStatusAndUserId(aadHttpWebRequest);
				}
				finally
				{
					ULS.CorrelationCloseExistingAndStartNew(mainThreadCorrelationId);
				}
				ULS.SendTraceTag(8777866u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Received result from FetchServiceAvailabilityAsync");
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8777867u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "FetchServiceAvailabilityAsync: " + ex.ToString());
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8777868u), ex);
				return new Tuple<bool, Guid>(item1: false, Guid.Empty);
			}
			monitor.Success();
		}
		return apiResult;
	}

	internal static void SetULSCorrelationId(Guid correlationId)
	{
		Guid guid = ULS.CorrelationGet();
		if (guid != correlationId)
		{
			ULS.CorrelationStart(correlationId);
		}
	}
}
