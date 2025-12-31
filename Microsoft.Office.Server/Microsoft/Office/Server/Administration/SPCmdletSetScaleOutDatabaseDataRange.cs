using System;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Set", "SPServerScaleOutDatabaseDataRange", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletSetScaleOutDatabaseDataRange : SPCmdlet
{
	private byte[] newRangePoint;

	private bool newRangePointDefined;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	public SPDatabasePipeBind Database { get; set; }

	[Parameter(Mandatory = true)]
	public SPScaleOutDataRange Range { get; set; }

	[Parameter(Mandatory = false)]
	public byte[] NewRangePoint
	{
		get
		{
			return newRangePoint;
		}
		set
		{
			newRangePoint = value;
			newRangePointDefined = true;
		}
	}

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
		if (!newRangePointDefined)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseRangePointMissing")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		SPScaleOutDatabase sPScaleOutDatabase = Database.Read() as SPScaleOutDatabase;
		if (sPScaleOutDatabase != null)
		{
			DateTime uTCDateTime = sPScaleOutDatabase.GetUTCDateTime();
			sPScaleOutDatabase.ExtendDataRange(NewRangePoint, IsUpperSubRange, asChanging: false, Range.RangeStart, Range.RangeEnd, IsUpperSubRange ? Range.UpperSubRangePoint : Range.LowerSubRangePoint, IsUpperSubRange ? Range.UpperSubRangeMode : Range.LowerSubRangeMode, IsUpperSubRange ? Range.LowerSubRangePoint : Range.UpperSubRangePoint, IsUpperSubRange ? Range.LowerSubRangeMode : Range.UpperSubRangeMode, SPScaleOutDatabaseMajorAction.Recovery, Guid.NewGuid(), 0, uTCDateTime, null);
		}
	}
}
