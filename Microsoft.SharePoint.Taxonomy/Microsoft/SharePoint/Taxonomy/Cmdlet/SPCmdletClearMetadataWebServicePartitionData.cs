using System;
using System.Management.Automation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Clear", "SPMetadataWebServicePartitionData", DefaultParameterSetName = "Default")]
internal class SPCmdletClearMetadataWebServicePartitionData : SPCmdlet
{
	private Guid rawPartitionId;

	private SPSiteSubscriptionPipeBind identity;

	private Guid? contentDatabaseId;

	private MetadataWebServiceApplicationProxy metadataServiceProxy;

	private SPMetadataServiceProxyCmdletPipeBind serviceProxyBind;

	private SPServiceContextPipeBind privateServiceContext;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Default")]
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

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 1)]
	[ValidateNotNull]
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

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "ServiceContext")]
	[ValidateNotNull]
	public SPServiceContextPipeBind ServiceContext
	{
		get
		{
			return privateServiceContext;
		}
		set
		{
			privateServiceContext = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter FromServiceDatabase { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public SPContentDatabasePipeBind FromContentDatabase { get; set; }

	protected override void InternalValidate()
	{
		metadataServiceProxy = serviceProxyBind.Read();
		if (metadataServiceProxy == null)
		{
			WriteError(new InvalidOperationException(Resources.GetString("ErrorNonexistingServiceApplication")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		switch (base.ParameterSetName)
		{
		case "Default":
		{
			SPSiteSubscription siteSubscription = Identity.Read();
			rawPartitionId = metadataServiceProxy.GetRawPartitionId(siteSubscription);
			break;
		}
		case "ServiceContext":
		{
			SPServiceContext sPServiceContext = ServiceContext.Read();
			rawPartitionId = sPServiceContext.SiteSubscriptionId.Id;
			break;
		}
		}
		if (FromContentDatabase != null)
		{
			if (FromServiceDatabase.IsPresent)
			{
				WriteError(new InvalidOperationException(Resources.GetString("ErrorCmdletSpecifiedBothDatabaseParams")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			SPContentDatabase sPContentDatabase = FromContentDatabase.Read();
			if (sPContentDatabase == null)
			{
				WriteError(new InvalidOperationException(Resources.GetString("ErrorCmdletCannotFindContentDatabase")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			else
			{
				contentDatabaseId = sPContentDatabase.Id;
			}
		}
		else if (FromServiceDatabase.IsPresent)
		{
			contentDatabaseId = Guid.Empty;
		}
	}

	protected override void InternalProcessRecord()
	{
		if (contentDatabaseId.HasValue)
		{
			metadataServiceProxy.ClearPartitionDataForDatabase(contentDatabaseId.Value, rawPartitionId);
		}
		else
		{
			metadataServiceProxy.ClearPartitionData(rawPartitionId);
		}
	}
}
