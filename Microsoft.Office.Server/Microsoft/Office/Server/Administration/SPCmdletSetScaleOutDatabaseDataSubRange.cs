using System;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Set", "SPServerScaleOutDatabaseDataSubRange", SupportsShouldProcess = true, DefaultParameterSetName = "AttachedDatabase")]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletSetScaleOutDatabaseDataSubRange : SPCmdlet
{
	private byte[] subRangePoint;

	private bool subRangePointDefined;

	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "AttachedDatabase")]
	[ValidateNotNull]
	public SPDatabasePipeBind Database { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "UnattachedDatabase")]
	[ValidateNotNullOrEmpty]
	public string ConnectionString { get; set; }

	[Parameter(Mandatory = false, ParameterSetName = "UnattachedDatabase")]
	public SwitchParameter IsAzureDatabase { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNull]
	public SPScaleOutDataRange Range { get; set; }

	[Parameter(Mandatory = false)]
	public byte[] SubRangePoint
	{
		get
		{
			return subRangePoint;
		}
		set
		{
			subRangePoint = value;
			subRangePointDefined = true;
		}
	}

	[Parameter(Mandatory = true)]
	public SPScaleOutDatabaseSubRangeMode SubRangeMode { get; set; }

	[Parameter(Mandatory = true)]
	public bool IsUpperSubRange { get; set; }

	[Parameter(Mandatory = false)]
	public SwitchParameter IgnoreSubRangePointOnBoundary { get; set; }

	protected override void InternalValidate()
	{
		if (base.ParameterSetName == "AttachedDatabase")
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
		}
		if (Range == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseRangeMissing")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!subRangePointDefined)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseSubRangePointMissing")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		if (IgnoreSubRangePointOnBoundary.IsPresent && IgnoreSubRangePointOnBoundary.ToBool())
		{
			if (IsUpperSubRange)
			{
				if (SPScaleOutDatabaseMap.CompareCompositeKey(SubRangePoint, Range.RangeEnd) == 0 && Range.UpperSubRangeMode == SPScaleOutDatabaseSubRangeMode.ReadWrite)
				{
					return;
				}
			}
			else if (SPScaleOutDatabaseMap.CompareCompositeKey(SubRangePoint, Range.RangeStart) == 0 && Range.LowerSubRangeMode == SPScaleOutDatabaseSubRangeMode.ReadWrite)
			{
				return;
			}
		}
		if (base.ParameterSetName == "AttachedDatabase")
		{
			SPScaleOutDatabase sPScaleOutDatabase = Database.Read() as SPScaleOutDatabase;
			if (sPScaleOutDatabase != null)
			{
				DateTime uTCDateTime = sPScaleOutDatabase.GetUTCDateTime();
				sPScaleOutDatabase.MarkDataSubRange(SubRangePoint, SubRangeMode, IsUpperSubRange, Range.RangeStart, Range.RangeEnd, IsUpperSubRange ? Range.UpperSubRangePoint : Range.LowerSubRangePoint, IsUpperSubRange ? Range.UpperSubRangeMode : Range.LowerSubRangeMode, IsUpperSubRange ? Range.LowerSubRangePoint : Range.UpperSubRangePoint, IsUpperSubRange ? Range.LowerSubRangeMode : Range.UpperSubRangeMode, SPScaleOutDatabaseMajorAction.Recovery, Guid.NewGuid(), 0, uTCDateTime, null);
			}
		}
		else if (base.ParameterSetName == "UnattachedDatabase")
		{
			bool isAzure = IsAzureDatabase.IsPresent && IsAzureDatabase.ToBool();
			DateTime uTCDateTime2 = SPScaleOutDatabase.GetUTCDateTime(ConnectionString, isAzure);
			SPScaleOutDatabase.MarkDataSubRange(SubRangePoint, SubRangeMode, IsUpperSubRange, Range.RangeStart, Range.RangeEnd, IsUpperSubRange ? Range.UpperSubRangePoint : Range.LowerSubRangePoint, IsUpperSubRange ? Range.UpperSubRangeMode : Range.LowerSubRangeMode, IsUpperSubRange ? Range.LowerSubRangePoint : Range.UpperSubRangePoint, IsUpperSubRange ? Range.LowerSubRangeMode : Range.UpperSubRangeMode, SPScaleOutDatabaseMajorAction.Recovery, Guid.NewGuid(), 0, uTCDateTime2, null, ConnectionString, isAzure);
		}
	}
}
