using System;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Clear", "SPServerScaleOutDatabaseDeletedDataSubRange", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletClearScaleOutDatabaseDeleteDataSubRange : SPCmdlet
{
	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPDatabasePipeBind Database { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNull]
	public SPScaleOutDataRange Range { get; set; }

	[Parameter(Mandatory = true)]
	public bool IsUpperSubRange { get; set; }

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
		if (Range == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseRangeMissing")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		SPScaleOutDatabase sPScaleOutDatabase = Database.Read() as SPScaleOutDatabase;
		if (sPScaleOutDatabase != null)
		{
			DateTime uTCDateTime = sPScaleOutDatabase.GetUTCDateTime();
			byte[] initialDeletedSubRangePoint = (IsUpperSubRange ? Range.UpperSubRangePoint : Range.LowerSubRangePoint);
			sPScaleOutDatabase.ClearDeletedSubRange(IsUpperSubRange, initialDeletedSubRangePoint, Range.RangeStart, Range.RangeEnd, SPScaleOutDatabaseMajorAction.Recovery, Guid.NewGuid(), 0, uTCDateTime, null);
		}
	}
}
