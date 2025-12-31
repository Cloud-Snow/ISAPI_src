using System;
using System.Data.SqlClient;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Remove", "SPServerScaleOutDatabase", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletRemoveScaleOutDatabase : SPCmdlet
{
	[Parameter(Mandatory = true)]
	public SPServiceApplicationPipeBind ServiceApplication { get; set; }

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	public SPDatabasePipeBind Database { get; set; }

	[Parameter(Mandatory = false)]
	public SwitchParameter DeleteData { get; set; }

	protected override void InternalValidate()
	{
		SPServiceApplication sPServiceApplication = ServiceApplication.Read();
		if (sPServiceApplication == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseServiceApplicationNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		else
		{
			SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = sPServiceApplication as SPScaleOutDatabaseServiceApplicationBase;
			if (sPScaleOutDatabaseServiceApplicationBase == null)
			{
				WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabaseServiceApplication")), ErrorCategory.InvalidArgument, ServiceApplication);
				SkipProcessCurrentRecord();
			}
		}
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
		SPScaleOutDatabaseDataRange sPScaleOutDatabaseDataRange = null;
		try
		{
			sPScaleOutDatabaseDataRange = sPScaleOutDatabase.GetDataRange();
		}
		catch (SqlException)
		{
		}
		catch (InvalidOperationException)
		{
		}
		sPScaleOutDatabaseDataRange?.TrimStaleSubRanges();
		if (sPScaleOutDatabaseDataRange == null || SPScaleOutDatabaseMap.CompareCompositeKey(sPScaleOutDatabaseDataRange.RangeStart, sPScaleOutDatabaseDataRange.RangeEnd) != 0)
		{
			ConfirmationMessage = sPScaleOutDatabase.Name;
		}
	}

	protected override void InternalProcessRecord()
	{
		SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = ServiceApplication.Read() as SPScaleOutDatabaseServiceApplicationBase;
		if (sPScaleOutDatabaseServiceApplicationBase != null)
		{
			SPScaleOutDatabase sPScaleOutDatabase = Database.Read() as SPScaleOutDatabase;
			if (sPScaleOutDatabase != null)
			{
				sPScaleOutDatabaseServiceApplicationBase.RemoveDatabase(sPScaleOutDatabase, DeleteData.IsPresent && DeleteData.ToBool());
			}
		}
	}
}
