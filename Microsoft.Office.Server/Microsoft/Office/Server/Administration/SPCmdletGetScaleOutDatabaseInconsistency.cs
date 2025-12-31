using System;
using System.Collections.Generic;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Get", "SPServerScaleOutDatabaseInconsistency", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletGetScaleOutDatabaseInconsistency : SPGetCmdletBase<SPScaleOutDatabaseInconsistency>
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

	protected override IEnumerable<SPScaleOutDatabaseInconsistency> RetrieveDataObjects()
	{
		SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = ServiceApplication.Read() as SPScaleOutDatabaseServiceApplicationBase;
		return sPScaleOutDatabaseServiceApplicationBase.GetScaleOutDatabaseInconsistencies();
	}
}
