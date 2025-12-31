using System;
using System.Globalization;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("Start", "SPContentDeploymentJob", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletStartContentDeploymentJob : SPCmdlet
{
	private ContentDeploymentJob job;

	private DateTime jobDeploySinceTime;

	private string snapshotName;

	[Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, Position = 0)]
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

	[Parameter(Mandatory = false)]
	public SwitchParameter WaitEnabled
	{
		get
		{
			return GetSwitch("WaitEnabled");
		}
		set
		{
			SetProp("WaitEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public string DeploySinceTime
	{
		get
		{
			return GetProp<string>("DeploySinceTime");
		}
		set
		{
			SetProp("DeploySinceTime", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter TestEnabled
	{
		get
		{
			return GetSwitch("TestEnabled");
		}
		set
		{
			SetProp("TestEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public string UseSpecificSnapshot
	{
		get
		{
			return GetProp<string>("UseSpecificSnapshot");
		}
		set
		{
			SetProp("UseSpecificSnapshot", value);
		}
	}

	protected override void InternalValidate()
	{
		base.InternalValidate();
		CommonUtilities.ConfirmNotNull(Identity, "Identity");
		job = Identity.Read();
		validateDeploySinceTime();
		snapshotName = null;
		if (base.Fields.Contains("UseSpecificSnapshot"))
		{
			snapshotName = UseSpecificSnapshot;
			if (string.IsNullOrEmpty(snapshotName))
			{
				throw new ArgumentNullException("UseSpecificSnapshot");
			}
		}
	}

	private void validateDeploySinceTime()
	{
		jobDeploySinceTime = DateTime.MinValue;
		if (base.Fields.Contains("DeploySinceTime"))
		{
			jobDeploySinceTime = Convert.ToDateTime(DeploySinceTime, CultureInfo.InvariantCulture);
			jobDeploySinceTime = DateTime.SpecifyKind(jobDeploySinceTime, DateTimeKind.Utc);
		}
	}

	protected override void InternalProcessRecord()
	{
		bool flag = true;
		if (base.Fields.Contains("WaitEnabled"))
		{
			flag = WaitEnabled.IsPresent;
		}
		bool flag2 = false;
		if (base.Fields.Contains("TestEnabled"))
		{
			flag2 = TestEnabled.IsPresent;
		}
		try
		{
			if (flag2)
			{
				job.Test(!flag, snapshotName);
			}
			else if (job.ExportMethod == SPExportMethodType.ExportChanges)
			{
				job.Run(!flag, jobDeploySinceTime, snapshotName);
			}
			else
			{
				job.Run(!flag, snapshotName);
			}
		}
		catch (SPException exception)
		{
			WriteError(exception, ErrorCategory.InvalidOperation, job);
			SkipProcessCurrentRecord();
		}
	}
}
