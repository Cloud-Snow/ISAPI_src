using System;
using System.IO;
using System.Management.Automation;
using System.Text;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Data.Sql;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Export", "SPServerScaleOutDatabaseTenantData", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletScaleOutDatabaseTenantDataExport : SPCmdlet
{
	private string absoluteFilePath;

	private SPScaleOutDatabaseServiceApplicationBase scaleOutDatabaseServiceApplication;

	private SqlPartitionKey sqlPartitionKey;

	private SPScaleOutDatabaseSqlSchema schema;

	[Parameter(Mandatory = true)]
	public string FilePath { get; set; }

	[Parameter(Mandatory = true)]
	public SPServiceApplicationPipeBind ServiceApplication { get; set; }

	[Parameter(Mandatory = true)]
	public Guid SiteSubscriptionId { get; set; }

	[Parameter(Mandatory = false)]
	public SwitchParameter Force { get; set; }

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
		absoluteFilePath = GetUnresolvedProviderPathFromPSPath(FilePath);
		if (File.Exists(absoluteFilePath) && (!Force.IsPresent || !Force.ToBool()))
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ExportFileAlreadyExist")), ErrorCategory.InvalidArgument, FilePath);
			SkipProcessCurrentRecord();
		}
		SiteSubscriptionId = scaleOutDatabaseServiceApplication.TransformTenantId(SiteSubscriptionId);
		sqlPartitionKey = scaleOutDatabaseServiceApplication.GetTenantRangeSqlPartitionKey(SiteSubscriptionId);
		schema = scaleOutDatabaseServiceApplication.GetSchema();
		if (sqlPartitionKey == null || schema == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseTenantMoveNotSupported")), ErrorCategory.InvalidArgument, ServiceApplication);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		using FileStream output = new FileStream(absoluteFilePath, FileMode.Create, FileAccess.Write);
		using BinaryWriter binaryWriter = new BinaryWriter(output, Encoding.Unicode);
		SPScaleOutDatabasePartitionManager sPScaleOutDatabasePartitionManager = new SPScaleOutDatabasePartitionManager(schema, SPLog.GetInstance("TENANTMOVEEXPORT"));
		sPScaleOutDatabasePartitionManager.Serialize(scaleOutDatabaseServiceApplication.GetMapProvider(), sqlPartitionKey, binaryWriter);
	}
}
