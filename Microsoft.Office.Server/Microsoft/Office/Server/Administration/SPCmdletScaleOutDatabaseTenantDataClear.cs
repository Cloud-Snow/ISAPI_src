using System;
using System.Management.Automation;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Data.Sql;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Clear", "SPServerScaleOutDatabaseTenantData", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletScaleOutDatabaseTenantDataClear : SPCmdlet
{
	private SPScaleOutDatabaseServiceApplicationBase scaleOutDatabaseServiceApplication;

	private SqlPartitionKey sqlPartitionKey;

	private SPScaleOutDatabaseSqlSchema schema;

	private int chunkSize = -1;

	[Parameter(Mandatory = true)]
	public SPServiceApplicationPipeBind ServiceApplication { get; set; }

	[Parameter(Mandatory = true)]
	public Guid SiteSubscriptionId { get; set; }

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
			scaleOutDatabaseServiceApplication = sPServiceApplication as SPScaleOutDatabaseServiceApplicationBase;
			if (scaleOutDatabaseServiceApplication == null)
			{
				WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabaseServiceApplication")), ErrorCategory.InvalidArgument, ServiceApplication);
				SkipProcessCurrentRecord();
			}
		}
		SiteSubscriptionId = scaleOutDatabaseServiceApplication.TransformTenantId(SiteSubscriptionId);
		sqlPartitionKey = scaleOutDatabaseServiceApplication.GetTenantRangeSqlPartitionKey(SiteSubscriptionId);
		schema = scaleOutDatabaseServiceApplication.GetSchema();
		chunkSize = scaleOutDatabaseServiceApplication.GetTenantPartitionDeleteChunkSize();
		if (sqlPartitionKey == null || schema == null || chunkSize == -1)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseTenantMoveNotSupported")), ErrorCategory.InvalidArgument, ServiceApplication);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		SPScaleOutDatabasePartitionManager sPScaleOutDatabasePartitionManager = new SPScaleOutDatabasePartitionManager(schema, SPLog.GetInstance("TENANTCLEAR"));
		sPScaleOutDatabasePartitionManager.ClearData(scaleOutDatabaseServiceApplication.GetMapProvider(), sqlPartitionKey, chunkSize);
	}
}
