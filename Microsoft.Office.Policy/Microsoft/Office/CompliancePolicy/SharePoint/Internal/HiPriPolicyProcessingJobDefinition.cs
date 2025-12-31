using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.Dar;
using Microsoft.Office.CompliancePolicy.SharePoint.Dar;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Internal;

[Guid("FEB0393C-DBD3-4D17-9B3D-356BF9BC37D6")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class HiPriPolicyProcessingJobDefinition : SPContentDatabaseJobDefinition
{
	internal const string JobName = "HiPriPolicyProcessing";

	public override bool EnableBackup => true;

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.HiPriPolicyProcessingJobTitle);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.HiPriPolicyProcessingJobDescription);

	public HiPriPolicyProcessingJobDefinition()
	{
	}

	public HiPriPolicyProcessingJobDefinition(SPWebApplication webApp)
		: base("HiPriPolicyProcessing", webApp)
	{
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		if (!SPContentDatabaseJobDefinition.CanProcessContentDatabase(contentDatabase))
		{
			ULS.SendTraceTag(9187353u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "HiPriPolicy Processing: SPContentDatabase [Id={0}, Name={1}, Status={2}, IsReadonly={3}] cannot be processed. Skip.", contentDatabase.Id, contentDatabase.Name, contentDatabase.Status, contentDatabase.IsReadOnly);
		}
		else
		{
			InternalExecute(contentDatabase, jobState);
		}
	}

	private static void InternalExecute(SPContentDatabase contentDatabase, SPJobState jobState, bool skipFlightCheck = false)
	{
		TimeSpan maxRunTime = TimeSpan.FromMinutes(15.0);
		DateTime utcNow = DateTime.UtcNow;
		ULS.SendTraceTag(6608161u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "HiPriPolicy Processing Job has started");
		if (skipFlightCheck)
		{
			ULS.SendTraceTag(6608162u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Skipping flight check for IPHiPriPolicyProcessing flight");
		}
		else if (!SPComplianceUtility.IsHiPriPolicyProcessingFlightEnaled())
		{
			ULS.SendTraceTag(6608163u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Skipping HiPriPolicyProcessing as IPHiPriPolicyProcessing flight is not enabled");
			return;
		}
		using (new SPMonitoredScope("HiPriPolicy Processing Job"))
		{
			if (GetWorkItemCount(contentDatabase) == 0)
			{
				ULS.SendTraceTag(6608192u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "HiPriPolicy Processing: No Dar TimerJob WorkItems found for Content Database: {0}. Skipping processing", contentDatabase.Name);
				return;
			}
			ULS.SendTraceTag(6608193u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "HiPriPolicy Processing: Content Database: {0} has a Dar TimerJob WorkItem. Trying to dequeue tasks", contentDatabase.Name);
			SPDarServiceProvider sPDarServiceProvider = null;
			DarTaskManager darTaskManager = null;
			bool flag = false;
			sPDarServiceProvider = new SPDarServiceProvider(contentDatabase, jobState);
			darTaskManager = new DarTaskManager(sPDarServiceProvider);
			while (!flag && (jobState == null || !jobState.ShouldStop))
			{
				flag = SPRunDarTasksUtil.RunDarTasks(darTaskManager, DarTaskCategory.High, "HiPriPolicyProcessing", maxRunTime, utcNow, jobState);
			}
		}
		ULS.SendTraceTag(6608194u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "HiPriPolicy Processing Job has finished.\nTime Spent: {0}. Content database {1}.", DateTime.UtcNow.Subtract(utcNow).ToString(), contentDatabase.Name);
	}

	private static int GetWorkItemCount(SPContentDatabase contentDatabase)
	{
		return SPWorkItemCollection.GetWorkItemCount(contentDatabase, SPComplianceConstants.DarTaskInfoWorkItemType);
	}
}
