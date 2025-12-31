using System;
using System.Collections.Generic;
using System.Globalization;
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

[Guid("906EE9BA-6B6F-4919-A126-568368F79538")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class SPDarMaintenanceJobDefinition : SPContentDatabaseJobDefinition
{
	internal const string JobName = "DarMaintenanceJob";

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.DarMaintenanceJobTitle);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.DarMaintenanceJobDescription);

	public SPDarMaintenanceJobDefinition()
	{
	}

	public SPDarMaintenanceJobDefinition(SPWebApplication webApp)
		: base("DarMaintenanceJob", webApp)
	{
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		ULS.SendTraceTag(9200712u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "[DarMaintenanceJob] DarTask maintenance job starts.");
		if (!SPContentDatabaseJobDefinition.CanProcessContentDatabase(contentDatabase))
		{
			ULS.SendTraceTag(9200713u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "[DarMaintenanceJob] SPContentDatabase [Id={0}, Name={1}, Status={2}, IsReadonly={3}] cannot be processed. Skip.", contentDatabase.Id, contentDatabase.Name, contentDatabase.Status, contentDatabase.IsReadOnly);
			return;
		}
		using (new SPMonitoredScope("DarTask maintenance job."))
		{
			SPDarServiceProvider spDarServiceProvider = new SPDarServiceProvider(contentDatabase, jobState);
			DarTaskManager taskManager = new DarTaskManager(spDarServiceProvider);
			SPRunDarTasksUtil.VisitAllCompliancePolicyCenterWebs(contentDatabase, "Maintain Compliance Center", readOnly: false, continueOnError: true, delegate(SPWeb policyCenterWeb, Guid subscriptionId)
			{
				using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(string.Format(CultureInfo.InvariantCulture, "DAR-Maintenance: {0}", new object[1] { contentDatabase.Name }), TaggingUtilities.ReserveTag(9200714u), TaggingUtilities.ReserveTag(9200715u), TaggingUtilities.ReserveTag(9200716u)))
				{
					bool flag = false;
					try
					{
						foreach (DarTaskAggregate item in spDarServiceProvider.DarTaskAggregateProvider.FindAll(subscriptionId.ToString()))
						{
							ULS.SendTraceTag(9200717u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "[DarMaintenanceJob] Clean and fix up task aggregate [{0}].", item.TaskType);
							try
							{
								taskManager.CleanAndFixUpTasks(item.TaskType, subscriptionId.ToString());
							}
							catch (Exception ex)
							{
								ULS.SendExceptionTag(9200718u, ULSCat.msoulscat_DLC_Policy, ex, "DarTask maintenance job failed for task aggregate [{0}] of site subsription [{1}].", item.TaskType, item.ScopeId);
								Dictionary<string, object> dictionary = new Dictionary<string, object>
								{
									["Database"] = contentDatabase.Name,
									["SiteUrl"] = policyCenterWeb.Url
								};
								sPReliabilityMonitor.UnexpectedFailure(ex);
								flag = true;
							}
						}
						using (SPDarTaskStore sPDarTaskStore = new SPDarTaskStore(policyCenterWeb, skipFeatureCheck: true))
						{
							ULS.SendTraceTag(9200719u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "[DarMaintenanceJob] Run work item fixup if necessary.");
							List<Guid> workItemIds = sPDarTaskStore.GetWorkItemIds();
							if (workItemIds.Count == 0)
							{
								DarFilter filter = new DarFilter
								{
									TaskStates = new DarTaskState[1] { DarTaskState.Ready }
								};
								List<DarTask> darTasks = sPDarTaskStore.GetDarTasks(filter);
								if (darTasks.Count > 0)
								{
									ULS.SendTraceTag(9200720u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "[DarMaintenanceJob] Fix work item for policy center [{0}] in content database [{1}] as there are {2:n0} pending tasks in task store.", policyCenterWeb.Url, contentDatabase.Name, darTasks.Count);
									ULSEvent.eventDlcDarTaskMaintenanceFixWorkItem_sss.Send(policyCenterWeb.Url, contentDatabase.Name, darTasks.Count.ToString(CultureInfo.InvariantCulture));
									sPDarTaskStore.CreateWorkItem();
								}
							}
						}
						if (!flag)
						{
							sPReliabilityMonitor.Success();
						}
					}
					catch (Exception ex2)
					{
						ULS.SendExceptionTag(9200721u, ULSCat.msoulscat_DLC_Policy, ex2, "[DarMaintenanceJob] DarTask maintenance job failed for policy center [{0}].", policyCenterWeb.Url);
						sPReliabilityMonitor.UnexpectedFailure(ex2, new Dictionary<string, object>
						{
							["Database"] = contentDatabase.Name,
							["SiteUrl"] = policyCenterWeb.Url
						});
					}
				}
				return jobState.ShouldStop;
			});
		}
		ULS.SendTraceTag(9200722u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "[DarMaintenanceJob] DarTask maintenance job has completed.");
	}
}
