namespace Microsoft.SharePoint.Administration;

internal struct SimpleUsageEventData
{
	internal bool IsClientGenerated;

	internal bool OnPrem;

	internal bool NoExportToCosmos;

	internal string UploaderTier;

	internal bool IsPublic;

	internal bool ToUsageDB;
}
