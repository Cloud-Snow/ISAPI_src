using System;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Clear", "SPServerScaleOutDatabaseLog", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletClearScaleOutDatabaseLog : SPCmdlet
{
	private const int DefaultLogEntryTimeout = 30;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPDatabasePipeBind Database { get; set; }

	[Parameter(Mandatory = false)]
	public int LogEntryTimeout { get; set; }

	public SPCmdletClearScaleOutDatabaseLog()
	{
		LogEntryTimeout = 30;
	}

	protected override void InternalValidate()
	{
		SPDatabase sPDatabase = Database.Read();
		SPScaleOutDatabase sPScaleOutDatabase = null;
		if (sPDatabase == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		else
		{
			sPScaleOutDatabase = sPDatabase as SPScaleOutDatabase;
			if (sPScaleOutDatabase == null)
			{
				WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabase")), ErrorCategory.InvalidArgument, Database);
				SkipProcessCurrentRecord();
			}
		}
		if (LogEntryTimeout < 0)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutLogEntryTimeOutNegative")), ErrorCategory.InvalidArgument, LogEntryTimeout);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		SPScaleOutDatabase sPScaleOutDatabase = Database.Read() as SPScaleOutDatabase;
		if (sPScaleOutDatabase != null)
		{
			sPScaleOutDatabase.ClearScaleOutLog(LogEntryTimeout);
		}
	}
}
