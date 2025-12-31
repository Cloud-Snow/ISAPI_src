using System;
using System.Collections.Generic;
using System.Management.Automation;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("New", "SPContentDeploymentJob", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletNewContentDeploymentJob : SPNewCmdletBase<ContentDeploymentJob>
{
	private ContentDeploymentPath path;

	private SPSchedule jobSchedule;

	private List<SPExportObject> jobExportObjectList;

	[Parameter(Mandatory = true)]
	public string Name
	{
		get
		{
			return GetProp<string>("Name");
		}
		set
		{
			SetProp("Name", value);
		}
	}

	[Parameter(Mandatory = false)]
	public string Description
	{
		get
		{
			return GetProp<string>("Description");
		}
		set
		{
			SetProp("Description", value);
		}
	}

	[Parameter(Mandatory = true)]
	public SPContentDeploymentPathPipeBind SPContentDeploymentPath
	{
		get
		{
			return GetProp<SPContentDeploymentPathPipeBind>("SPContentDeploymentPath");
		}
		set
		{
			SetProp("SPContentDeploymentPath", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SPWebPipeBind[] Scope
	{
		get
		{
			return GetProp<SPWebPipeBind[]>("Scope");
		}
		set
		{
			SetProp("Scope", value);
		}
	}

	[Parameter(Mandatory = false)]
	public string Schedule
	{
		get
		{
			return GetProp<string>("Schedule");
		}
		set
		{
			SetProp("Schedule", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter ScheduleEnabled
	{
		get
		{
			return GetSwitch("ScheduleEnabled");
		}
		set
		{
			SetProp("ScheduleEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter IncrementalEnabled
	{
		get
		{
			return GetSwitch("IncrementalEnabled");
		}
		set
		{
			SetProp("IncrementalEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public ContentDeploymentSqlSnapshotSetting SqlSnapshotSetting
	{
		get
		{
			return GetPropV<ContentDeploymentSqlSnapshotSetting>("SqlSnapshotSetting");
		}
		set
		{
			SetProp("SqlSnapshotSetting", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter HostingSupportEnabled
	{
		get
		{
			return GetSwitch("HostingSupportEnabled");
		}
		set
		{
			SetProp("HostingSupportEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public ContentDeploymentNotificationSettings EmailNotifications
	{
		get
		{
			return GetPropV<ContentDeploymentNotificationSettings>("EmailNotifications");
		}
		set
		{
			SetProp("EmailNotifications", value);
		}
	}

	[Parameter(Mandatory = false)]
	public string[] EmailAddresses
	{
		get
		{
			return GetProp<string[]>("EmailAddresses");
		}
		set
		{
			SetProp("EmailAddresses", value);
		}
	}

	protected override void InternalValidate()
	{
		base.InternalValidate();
		validatePath();
		validateSchedule();
		validateScope();
	}

	private void validatePath()
	{
		CommonUtilities.ConfirmNotNull(SPContentDeploymentPath, "SPContentDeploymentPath");
		path = SPContentDeploymentPath.Read();
	}

	private void validateSchedule()
	{
		if (Schedule != null)
		{
			jobSchedule = SPSchedule.FromString(Schedule);
		}
	}

	private void validateScope()
	{
		if (Scope != null)
		{
			jobExportObjectList = SPCmdletContentDeploymentJobUtility.validateScope(path.SourceSiteUrl, Scope);
			return;
		}
		jobExportObjectList = new List<SPExportObject>();
		using SPSite sPSite = new SPSite(path.SourceSiteUrl);
		SPExportObject sPExportObject = new SPExportObject();
		sPExportObject.Type = SPDeploymentObjectType.Site;
		sPExportObject.Id = sPSite.ID;
		sPExportObject.IncludeDescendants = SPIncludeDescendants.All;
		sPExportObject.Url = "/";
		jobExportObjectList.Add(sPExportObject);
	}

	protected override ContentDeploymentJob CreateDataObject()
	{
		ContentDeploymentJob contentDeploymentJob = null;
		ContentDeploymentJobCollection allJobs = ContentDeploymentJob.GetAllJobs();
		contentDeploymentJob = allJobs.Add();
		updateDataObject(contentDeploymentJob);
		return contentDeploymentJob;
	}

	private void updateDataObject(ContentDeploymentJob job)
	{
		if (Name != null)
		{
			job.Name = Name;
		}
		if (Description != null)
		{
			job.Description = Description;
		}
		job.Path = path;
		job.JobType = ContentDeploymentJobType.ServerToServer;
		job.IsQuickDeployJob = false;
		job.SqlSnapshotSetting = ContentDeploymentSqlSnapshotSetting.None;
		if (base.Fields.Contains("SqlSnapshotSetting"))
		{
			job.SqlSnapshotSetting = SqlSnapshotSetting;
		}
		job.NotificationSettings = ContentDeploymentNotificationSettings.None;
		if (base.Fields.Contains("EmailNotifications"))
		{
			job.NotificationSettings = EmailNotifications;
		}
		updateBooleanParameter(job);
		updateScope(job);
		updateEmail(job);
		if (Schedule != null)
		{
			updateContentDeploymentJob(job);
			job.TimerJobDefinition.Schedule = jobSchedule;
		}
		updateContentDeploymentJob(job);
	}

	private void updateContentDeploymentJob(ContentDeploymentJob job)
	{
		try
		{
			job.Update();
		}
		catch (SPException exception)
		{
			WriteError(exception, ErrorCategory.InvalidOperation, job);
			SkipProcessCurrentRecord();
		}
	}

	private void updateBooleanParameter(ContentDeploymentJob job)
	{
		job.IsEnabled = true;
		if (base.Fields.Contains("ScheduleEnabled"))
		{
			job.IsEnabled = ScheduleEnabled.IsPresent;
		}
		job.ExportMethod = SPExportMethodType.ExportChanges;
		if (base.Fields.Contains("IncrementalEnabled"))
		{
			if (IncrementalEnabled.IsPresent)
			{
				job.ExportMethod = SPExportMethodType.ExportChanges;
			}
			else
			{
				job.ExportMethod = SPExportMethodType.ExportAll;
			}
		}
		job.HostingSupportEnabled = false;
		if (base.Fields.Contains("HostingSupportEnabled"))
		{
			job.HostingSupportEnabled = HostingSupportEnabled.IsPresent;
		}
	}

	private void updateScope(ContentDeploymentJob job)
	{
		job.ExportObjects.Clear();
		foreach (SPExportObject jobExportObject in jobExportObjectList)
		{
			job.ExportObjects.Add(jobExportObject);
		}
	}

	private void updateEmail(ContentDeploymentJob job)
	{
		if (EmailAddresses != null)
		{
			if (job.NotificationSettings != ContentDeploymentNotificationSettings.None)
			{
				job.NotificationEmailAddresses = combineEmailAddresses(EmailAddresses);
			}
			else
			{
				WriteError(new ArgumentException(Resources.GetString("CmdletParameterIgnoreEmailAddressesErrorMessage")), ErrorCategory.InvalidArgument, EmailNotifications);
			}
		}
	}

	private static string combineEmailAddresses(string[] emailAddresses)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string value in emailAddresses)
		{
			stringBuilder.Append(value);
			stringBuilder.Append(";");
		}
		return stringBuilder.ToString();
	}
}
