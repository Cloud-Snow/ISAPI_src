namespace Microsoft.SharePoint.Administration;

internal enum SPJobTypeNative
{
	Nil = -1,
	Min = 0,
	ImmediateAlerts = 0,
	DeadSiteDelete = 1,
	DiskQuotaWarning = 2,
	ChangeLog = 3,
	RecycleBinCleanup = 4,
	Max = 5
}
