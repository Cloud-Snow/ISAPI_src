using System;
using System.Management.Automation;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Export", "SPMetadataWebServicePartitionData")]
internal class SPCmdletExportMetadataWebServicePartitionData : SPCmdlet
{
	private string path;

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
	public SwitchParameter NoCompression { get; set; }

	protected override void InternalValidate()
	{
		siteSubscription = Identity.Read();
		metadataServiceProxy = ServiceProxy.Read();
		if (metadataServiceProxy == null)
		{
			WriteError(new InvalidOperationException(Resources.GetString("ErrorNonexistingServiceApplication")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		metadataServiceProxy.ExportPartitionData(metadataServiceProxy.GetRawPartitionId(siteSubscription), Path, NoCompression.IsPresent);
	}
}
