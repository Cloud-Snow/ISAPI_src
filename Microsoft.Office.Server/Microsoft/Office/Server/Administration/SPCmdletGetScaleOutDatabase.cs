using System;
using System.Collections.Generic;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Get", "SPServerScaleOutDatabase", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletGetScaleOutDatabase : SPGetCmdletBase<SPDatabase>
{
	[Parameter(Mandatory = true)]
	public SPServiceApplicationPipeBind ServiceApplication { get; set; }

	protected override void InternalValidate()
	{
		SPServiceApplication sPServiceApplication = ServiceApplication.Read();
		if (sPServiceApplication == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseServiceApplicationNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
			return;
		}
		SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = sPServiceApplication as SPScaleOutDatabaseServiceApplicationBase;
		if (sPScaleOutDatabaseServiceApplicationBase == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabaseServiceApplication")), ErrorCategory.InvalidArgument, ServiceApplication);
			SkipProcessCurrentRecord();
		}
	}

	protected override IEnumerable<SPDatabase> RetrieveDataObjects()
	{
		SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = ServiceApplication.Read() as SPScaleOutDatabaseServiceApplicationBase;
		return new List<SPDatabase>(sPScaleOutDatabaseServiceApplicationBase.GetScaleOutDatabases());
	}
}
