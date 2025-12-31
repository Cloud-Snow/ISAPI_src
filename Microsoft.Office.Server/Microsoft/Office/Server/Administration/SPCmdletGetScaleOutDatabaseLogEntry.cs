using System;
using System.Collections.Generic;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Get", "SPServerScaleOutDatabaseLogEntry", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletGetScaleOutDatabaseLogEntry : SPGetCmdletBase<SPScaleOutDatabaseLogEntry>
{
	private bool rangeLimitPointSet;

	private byte[] rangeLimitPoint;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPDatabasePipeBind Database { get; set; }

	[Parameter(Mandatory = true)]
	public int Count { get; set; }

	[Parameter(Mandatory = false)]
	public SPScaleOutDatabaseMajorAction? MajorAction { get; set; }

	[Parameter(Mandatory = false)]
	public Guid? CorrelationId { get; set; }

	[Parameter(Mandatory = false)]
	public byte[] RangeLimitPoint
	{
		get
		{
			return rangeLimitPoint;
		}
		set
		{
			rangeLimitPoint = value;
			rangeLimitPointSet = true;
		}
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
		if (!MajorAction.HasValue && (CorrelationId.HasValue || RangeLimitPoint != null))
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutLogQueryMajorActionMissing")), ErrorCategory.InvalidArgument, null);
			SkipProcessCurrentRecord();
		}
		if (!CorrelationId.HasValue && RangeLimitPoint != null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutLogQueryCorrelationIdMissing")), ErrorCategory.InvalidArgument, null);
			SkipProcessCurrentRecord();
		}
	}

	protected override IEnumerable<SPScaleOutDatabaseLogEntry> RetrieveDataObjects()
	{
		SPScaleOutDatabase sPScaleOutDatabase = Database.Read() as SPScaleOutDatabase;
		IEnumerable<SPScaleOutDatabaseLogEntry> result = null;
		if (sPScaleOutDatabase != null)
		{
			result = (rangeLimitPointSet ? sPScaleOutDatabase.GetScaleOutLogEntries(Count, MajorAction.Value, CorrelationId.Value, RangeLimitPoint) : (CorrelationId.HasValue ? sPScaleOutDatabase.GetScaleOutLogEntries(Count, MajorAction.Value, CorrelationId.Value) : ((!MajorAction.HasValue) ? sPScaleOutDatabase.GetScaleOutLogEntries(Count) : sPScaleOutDatabase.GetScaleOutLogEntries(Count, MajorAction.Value))));
		}
		return result;
	}
}
