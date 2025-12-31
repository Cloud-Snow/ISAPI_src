namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;

internal interface IOfficeGraphTenantUserStatusInfo
{
	bool IsOfficeGraphFlightEnabled();

	bool IsDelveAvailabilityFeatureTurnedOff();

	bool IsOfficeGraphOptedOutByTenantAdmin();

	bool IsOfficeGraphDisabledInUserSettings();
}
