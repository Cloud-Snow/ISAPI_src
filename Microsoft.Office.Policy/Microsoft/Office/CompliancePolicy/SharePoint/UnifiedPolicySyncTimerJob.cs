using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.SharePoint.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

[Guid("688D808E-5A58-4AEC-BC1F-F1A2B352F101")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class UnifiedPolicySyncTimerJob : SyncTimerJobBase
{
	public const string JobName = "UnifiedPolicySyncJob";

	public static readonly Guid WorkItemGuidType = new Guid("D5116DA6-1A46-46A0-A4AB-A5A45D4260D1");

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.UnifiedPolicySyncJobTitle);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.UnifiedPolicySyncJobDescription);

	public override int BatchFetchLimit => base.Configuration.PolicySyncJobBatchFetchLimit;

	protected override int WorkItemsPerJob => base.Configuration.MaxSyncWorkItemsPerJob;

	public UnifiedPolicySyncTimerJob()
	{
	}

	public UnifiedPolicySyncTimerJob(SPWebApplication webApp, SPSyncAgentConfiguration configuration)
		: base("UnifiedPolicySyncJob", webApp, configuration)
	{
	}

	public override Guid WorkItemType()
	{
		return WorkItemGuidType;
	}
}
