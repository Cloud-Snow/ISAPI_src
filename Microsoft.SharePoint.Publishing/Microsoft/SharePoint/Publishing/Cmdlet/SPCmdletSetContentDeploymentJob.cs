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

[Cmdlet("Set", "SPContentDeploymentJob", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetContentDeploymentJob : SPSetCmdletBase<ContentDeploymentJob>
{
	private ContentDeploymentJob job;

	private SPSchedule jobSchedule;

	private List<SPExportObject> jobExportObjectList;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPContentDeploymentJobPipeBind Identity
	{
		get
		{
			return GetProp<SPContentDeploymentJobPipeBind>("Identity");
		}
		set
		{
			SetProp("Identity", value);
		}
	}

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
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

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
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
		CommonUtilities.ConfirmNotNull(Identity, "Identity");
		job = Identity.Read();
		validateSchedule();
		validateScope();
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
			jobExportObjectList = SPCmdletContentDeploymentJobUtility.validateScope(job.Path.SourceSiteUrl, Scope);
		}
	}

	protected override void UpdateDataObject()
	{
		if (Name != null)
		{
			job.Name = Name;
		}
		if (Description != null)
		{
			job.Description = Description;
		}
		if (Schedule != null)
		{
			job.TimerJobDefinition.Schedule = jobSchedule;
		}
		if (base.Fields.Contains("SqlSnapshotSetting"))
		{
			job.SqlSnapshotSetting = SqlSnapshotSetting;
		}
		if (base.Fields.Contains("EmailNotifications"))
		{
			job.NotificationSettings = EmailNotifications;
		}
		updateBooleanParameter();
		updateScope();
		updateEmail();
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

	private void updateBooleanParameter()
	{
		if (base.Fields.Contains("ScheduleEnabled"))
		{
			job.IsEnabled = ScheduleEnabled.IsPresent;
		}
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
		if (base.Fields.Contains("HostingSupportEnabled"))
		{
			job.HostingSupportEnabled = HostingSupportEnabled.IsPresent;
		}
	}

	private void updateScope()
	{
		if (Scope == null)
		{
			return;
		}
		job.ExportObjects.Clear();
		foreach (SPExportObject jobExportObject in jobExportObjectList)
		{
			job.ExportObjects.Add(jobExportObject);
		}
	}

	private void updateEmail()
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
