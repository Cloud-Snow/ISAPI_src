using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Net;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Delve;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;

internal class DelveAvailabilityDataSource
{
	private static readonly Guid MsitTenantId = new Guid("ec63b09b-9748-47ba-9018-beeadd405204");

	private static readonly Guid EdogTenantId = new Guid("621b3b90-c0f0-4bd6-8eb6-615fb5730b38");

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IAadGraphQueryExecutor queryExecutor;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities serviceFabricUtilities;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IOfficeGraphTenantUserStatusInfo officeGraphStatusInfo;

	public DelveAvailabilityDataSource()
	{
		officeGraphStatusInfo = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.OfficeGraphStatusSharePointOm();
	}

	public DelveAvailabilityDataSource(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory factory)
	{
		queryExecutor = factory.CreateAadGraphQueryExecutor();
		serviceFabricUtilities = factory.CreateServiceFabricUtilities();
		officeGraphStatusInfo = factory.CreateOfficeGraphTenantUserStatusInfo();
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability> GetDelveAvailability()
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			ULS.SendTraceTag(7354182u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability start.");
			if (officeGraphStatusInfo.IsDelveAvailabilityFeatureTurnedOff())
			{
				ULS.SendTraceTag(7909794u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability IsDelveEnabled disabled. Returning 'Enabled' to all requests");
				return Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.Enabled;
			}
			bool officeGraphFlightEnabled = officeGraphStatusInfo.IsOfficeGraphFlightEnabled();
			ULS.SendTraceTag(7354183u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability OfficeGraphFlightEnabled : {0}.", officeGraphFlightEnabled);
			bool optedOutByTeantAdmin = officeGraphStatusInfo.IsOfficeGraphOptedOutByTenantAdmin();
			ULS.SendTraceTag(7354184u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability OptedOutByTenantAdmin : {0}.", optedOutByTeantAdmin);
			bool disabledInUserSettings = officeGraphStatusInfo.IsOfficeGraphDisabledInUserSettings();
			ULS.SendTraceTag(7354185u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability DisabledInUserSettings : {0}.", disabledInUserSettings);
			Guid currentTenantId = serviceFabricUtilities.CurrentTenantId;
			ULS.SendTraceTag(7354187u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability CurrentTenantId : {0}.", currentTenantId.ToString("D"));
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability availabilityStatus;
			if (officeGraphFlightEnabled)
			{
				bool userLicenseAvailable = await IsUserLicenseExists().ConfigureAwait(continueOnCapturedContext: false);
				ULS.SendTraceTag(7354188u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability User license available : {0}", userLicenseAvailable);
				availabilityStatus = ((!userLicenseAvailable) ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.NoLicense : (optedOutByTeantAdmin ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.TenantOptedOut : (disabledInUserSettings ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.UserOptedOut : Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.Enabled)));
			}
			else
			{
				availabilityStatus = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.NotFlighted;
			}
			if (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.NoLicense == availabilityStatus && (MsitTenantId == currentTenantId || EdogTenantId == currentTenantId))
			{
				availabilityStatus = (disabledInUserSettings ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.UserOptedOut : Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.Enabled);
			}
			ULS.SendTraceTag(7354189u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability AvailabilityStatus : {0}.", availabilityStatus);
			return availabilityStatus;
		}
		finally
		{
			ULS.SendTraceTag(7354190u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.GetDelveAvailability Ended. RunningTime: [{0}]", stopwatch.ElapsedMilliseconds);
		}
	}

	public async Task<Tuple<bool, Guid>> GetLicenseStatusAndUserId(HttpWebRequest webRequest)
	{
		Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.AadGraphQueryExecutor graphQueryExecutor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.AadGraphQueryExecutor(new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.AadGraphHttpClient(), new Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.SharePointOmUtilities());
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser user = await graphQueryExecutor.GetUserProfileAsync(webRequest).ConfigureAwait(continueOnCapturedContext: false);
		bool isLicenseAvailable = LicenseCheckCore(user);
		if (!isLicenseAvailable && (MsitTenantId == Microsoft.Office.Server.Search.Delve.DelveUtils.TenantId || EdogTenantId == Microsoft.Office.Server.Search.Delve.DelveUtils.TenantId))
		{
			isLicenseAvailable = true;
		}
		return new Tuple<bool, Guid>(isLicenseAvailable, user.ObjectId);
	}

	public bool CheckFlightAndTenantOptOutStatus()
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			if (officeGraphStatusInfo.IsDelveAvailabilityFeatureTurnedOff())
			{
				ULS.SendTraceTag(8777869u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.CheckFlightAndTenantOptOut IsDelveEnabled disabled. Returning 'Enabled' to all requests");
				return true;
			}
			bool flag = officeGraphStatusInfo.IsOfficeGraphFlightEnabled();
			bool flag2 = officeGraphStatusInfo.IsOfficeGraphOptedOutByTenantAdmin();
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability serviceAvailability = ((!flag) ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.NotFlighted : (flag2 ? Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.TenantOptedOut : Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.Enabled));
			ULS.SendTraceTag(8777870u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.CheckFlightAndTenantOptOut AvailabilityStatus : {0}.", serviceAvailability);
			return serviceAvailability == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability.Enabled;
		}
		finally
		{
			ULS.SendTraceTag(8777871u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.CheckFlightAndTenantOptOut Ended. RunningTime: [{0}]", stopwatch.ElapsedMilliseconds);
		}
	}

	private async Task<bool> IsUserLicenseExists()
	{
		return LicenseCheckCore(await queryExecutor.GetUserProfileAsync().ConfigureAwait(continueOnCapturedContext: false));
	}

	private bool LicenseCheckCore(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser user)
	{
		try
		{
			ULS.SendTraceTag(7354191u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.LicenseCheckCore start.");
			if (user == null)
			{
				ULS.SendTraceTag(7444548u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.LicenseCheckCore User object from Azure is null.");
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledAadGraphQueryFailed, "Cannot retrieve user object.");
			}
			List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphAssignedLicense> assignedLicenses = user.AssignedLicenses;
			if (assignedLicenses == null || assignedLicenses.Count == 0)
			{
				ULS.SendTraceTag(7444549u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.LicenseCheckCore User AssignedLicense are null.");
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledAadGraphQueryFailed, "No assigned license for the user.");
			}
			if (assignedLicenses.Any((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphAssignedLicense license) => Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveSkuConstants.DelveEnabledSkus.ContainsKey(license.SkuId)))
			{
				List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphAssignedPlan> assignedPlans = user.AssignedPlans;
				if (assignedPlans == null || assignedPlans.Count == 0)
				{
					ULS.SendTraceTag(7444550u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.LicenseCheckCore User AssignedPlans are null.");
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledAadGraphQueryFailed, "No assigned plans for the user.");
				}
				return assignedPlans.Any((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphAssignedPlan plan) => Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.DelveSkuConstants.SharePointServicePlans.ContainsKey(plan.ServicePlanId) && string.Compare("enabled", plan.CapabilityStatus, StringComparison.InvariantCultureIgnoreCase) == 0);
			}
			return false;
		}
		finally
		{
			ULS.SendTraceTag(7354192u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "DelveAvailabilityDataSource.LicenseCheckCore end.");
		}
	}
}
