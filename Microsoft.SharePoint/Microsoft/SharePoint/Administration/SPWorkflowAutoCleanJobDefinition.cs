using System;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Administration;

[Guid("EF947F83-B39F-4eb1-BA0C-FB9F239AB229")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal class SPWorkflowAutoCleanJobDefinition : SPWorkItemJobDefinition
{
	internal const string DefaultName = "job-workflow-autoclean";

	public override string DisplayName => SPResource.GetString("TimerJobTitleWorkflowAutoClean");

	public override string Description => SPResource.GetString("WorkflowAutoCleanJobDescription");

	public override bool EnableBackup => true;

	public SPWorkflowAutoCleanJobDefinition()
	{
	}

	public SPWorkflowAutoCleanJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
		base.Schedule = SPSchedule.FromString("daily between 22:00:00 and 6:00:00");
		base.IsDisabled = webApplication.Farm.InitializationSettings.GetValueOrDefault(SPFarmInitializationSettings.Network_LegacyWorkflowNotEnabled, defaultValue: false);
	}

	public override void Execute(SPJobState jobState)
	{
		try
		{
			SPWebApplication sPWebApplication = base.Parent as SPWebApplication;
			SPContentDatabase sPContentDatabase = sPWebApplication.ContentDatabases[jobState.TargetInstanceId];
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_AutoCleanupWorkflows();
			sPSqlCommand.CommandTimeout = 1000;
			sPContentDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch
		{
		}
		base.Execute(jobState);
	}

	public override Guid WorkItemType()
	{
		return SPWorkflowGUIDs.WorkflowAutoCleanType;
	}

	protected override bool ProcessWorkItem(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		try
		{
			SPSqlCommand sPSqlCommand;
			using (sPSqlCommand = SPStoredProceduresContent.proc_AutoDropWorkflows(workItem.SiteId, null, workItem.ParentId, workItem.ItemId, null, null, 1, null))
			{
				sPSqlCommand.CommandTimeout = 2000;
				contentDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
			}
		}
		catch
		{
		}
		finally
		{
			workItem.Delete();
		}
		return true;
	}
}
