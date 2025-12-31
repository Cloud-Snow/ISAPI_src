using System;
using System.Management.Automation;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Remove", "SPSiteSubscriptionMetadataConfig", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal class SPCmdletRemoveSiteSubscriptionMetadataConfig : SPRemoveCmdletBase<MetadataWebServiceApplicationProxy>
{
	private SPSiteSubscriptionPipeBind identity;

	private SPMetadataServiceProxyCmdletPipeBind serviceProxy;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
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

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPMetadataServiceProxyCmdletPipeBind ServiceProxy
	{
		get
		{
			return serviceProxy;
		}
		set
		{
			serviceProxy = value;
		}
	}

	protected override void InternalValidate()
	{
		if (ServiceProxy != null)
		{
			base.DataObject = ServiceProxy.Read();
		}
		if (null == base.DataObject)
		{
			SkipProcessCurrentRecord();
		}
	}

	protected override void DeleteDataObject()
	{
		Guid rawPartitionId = base.DataObject.GetRawPartitionId(Identity.Read());
		base.DataObject.DeleteServiceSettings(rawPartitionId);
	}
}
