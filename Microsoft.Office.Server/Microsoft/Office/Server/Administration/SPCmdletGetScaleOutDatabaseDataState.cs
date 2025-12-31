using System;
using System.Collections.Generic;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Get", "SPServerScaleOutDatabaseDataState", SupportsShouldProcess = true, DefaultParameterSetName = "AttachedDatabase")]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletGetScaleOutDatabaseDataState : SPGetCmdletBase<SPScaleOutDatabaseDataState>
{
	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "AttachedDatabase")]
	[ValidateNotNull]
	public SPDatabasePipeBind Database { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "UnattachedDatabase")]
	[ValidateNotNullOrEmpty]
	public string ConnectionString { get; set; }

	[Parameter(Mandatory = false, ParameterSetName = "UnattachedDatabase")]
	public SwitchParameter IsAzureDatabase { get; set; }

	protected override void InternalValidate()
	{
		if (!(base.ParameterSetName == "AttachedDatabase"))
		{
			return;
		}
		SPDatabase sPDatabase = Database.Read();
		SPScaleOutDatabase sPScaleOutDatabase = null;
		if (sPDatabase == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
			return;
		}
		sPScaleOutDatabase = sPDatabase as SPScaleOutDatabase;
		if (sPScaleOutDatabase == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabase")), ErrorCategory.InvalidArgument, Database);
			SkipProcessCurrentRecord();
		}
	}

	protected override IEnumerable<SPScaleOutDatabaseDataState> RetrieveDataObjects()
	{
		SPScaleOutDatabaseDataState[] result = null;
		SPScaleOutDatabaseDataState sPScaleOutDatabaseDataState = null;
		long totalWeight = -1L;
		int num = -1;
		if (base.ParameterSetName == "AttachedDatabase")
		{
			SPScaleOutDatabase sPScaleOutDatabase = Database.Read() as SPScaleOutDatabase;
			if (sPScaleOutDatabase != null)
			{
				SPScaleOutDatabaseDataRange dataRange = sPScaleOutDatabase.GetDataRange();
				num = sPScaleOutDatabase.GetPartitionsCountAndWeight(out totalWeight);
				sPScaleOutDatabaseDataState = new SPScaleOutDatabaseDataState(num, totalWeight, dataRange, sPScaleOutDatabase);
			}
		}
		else if (base.ParameterSetName == "UnattachedDatabase")
		{
			bool isAzure = IsAzureDatabase.IsPresent && IsAzureDatabase.ToBool();
			SPScaleOutDatabaseDataRange dataRange2 = SPScaleOutDatabase.GetDataRange(ConnectionString, isAzure);
			num = SPScaleOutDatabase.GetPartitionsCountAndWeight(ConnectionString, isAzure, out totalWeight);
			sPScaleOutDatabaseDataState = new SPScaleOutDatabaseDataState(num, totalWeight, dataRange2, null);
		}
		if (sPScaleOutDatabaseDataState != null)
		{
			result = new SPScaleOutDatabaseDataState[1] { sPScaleOutDatabaseDataState };
		}
		return result;
	}
}
