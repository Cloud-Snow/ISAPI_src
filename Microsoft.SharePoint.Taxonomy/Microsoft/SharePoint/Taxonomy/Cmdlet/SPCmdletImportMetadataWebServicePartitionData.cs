using System;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Import", "SPMetadataWebServicePartitionData")]
internal class SPCmdletImportMetadataWebServicePartitionData : SPCmdlet
{
	private bool passThrough;

	private string path;

	private Guid? targetDBId;

	private SPSiteSubscription siteSubscription;

	private SPSiteSubscriptionPipeBind identity;

	private MetadataWebServiceApplicationProxy metadataServiceProxy;

	private SPMetadataServiceProxyCmdletPipeBind serviceProxyBind;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public SPSiteSubscriptionPipeBind Identity
	{
		get
		{
			return identity;
		}
		set
		{
			identity = value;
		}
	}

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string Path
	{
		get
		{
			return path;
		}
		set
		{
			path = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPMetadataServiceProxyCmdletPipeBind ServiceProxy
	{
		get
		{
			return serviceProxyBind;
		}
		set
		{
			serviceProxyBind = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter ToServiceDatabase { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public SPContentDatabasePipeBind ToContentDatabase { get; set; }

	[Parameter(Mandatory = false)]
	public SwitchParameter NoCompression { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateSet(new string[] { "true", "false" })]
	public SwitchParameter OverwriteExisting
	{
		get
		{
			return passThrough;
		}
		set
		{
			passThrough = value;
		}
	}

	protected override void InternalValidate()
	{
		siteSubscription = Identity.Read();
		metadataServiceProxy = serviceProxyBind.Read();
		if (metadataServiceProxy == null)
		{
			WriteError(new InvalidOperationException(Resources.GetString("ErrorNonexistingServiceApplication")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (ToContentDatabase != null)
		{
			if (ToServiceDatabase.IsPresent)
			{
				WriteError(new InvalidOperationException(Resources.GetString("ErrorCmdletSpecifiedBothDatabaseParams")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			SPContentDatabase sPContentDatabase = ToContentDatabase.Read();
			if (sPContentDatabase == null)
			{
				WriteError(new InvalidOperationException(Resources.GetString("ErrorCmdletCannotFindContentDatabase")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			else
			{
				targetDBId = sPContentDatabase.Id;
			}
		}
		else if (ToServiceDatabase.IsPresent)
		{
			targetDBId = Guid.Empty;
		}
	}

	protected override void InternalProcessRecord()
	{
		if (targetDBId.HasValue)
		{
			metadataServiceProxy.ImportPartitionDataToDatabase(targetDBId.Value, metadataServiceProxy.GetRawPartitionId(siteSubscription), Path, OverwriteExisting.ToBool(), NoCompression.IsPresent);
		}
		else
		{
			metadataServiceProxy.ImportPartitionData(metadataServiceProxy.GetRawPartitionId(siteSubscription), Path, OverwriteExisting.ToBool(), NoCompression.IsPresent);
		}
	}
}
