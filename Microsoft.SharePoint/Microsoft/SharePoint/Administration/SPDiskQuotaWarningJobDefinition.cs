using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Administration;

[Guid("0434F18C-6164-4162-BC04-F7B2F0D298C2")]
internal class SPDiskQuotaWarningJobDefinition : SPNativeDatabaseJobDefinition
{
	internal const string DefaultName = "job-diskquota-warning";

	public override string DisplayName => SPResource.GetString("TimerJobTitleDiskQuotaWarning");

	internal override SPJobTypeNative JobType => SPJobTypeNative.DiskQuotaWarning;

	public override bool EnableBackup => true;

	public override string Description => SPResource.GetString("DiskQuotaWarningJobDescription");

	public SPDiskQuotaWarningJobDefinition()
	{
	}

	public SPDiskQuotaWarningJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}
}
