using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Management.Automation;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Get", "SPMetadataServiceApplicationProxy")]
internal class SPCmdletGetMetadataServiceProxy : SPGetCmdletBase<MetadataWebServiceApplicationProxy>
{
	private SPMetadataServiceProxyCmdletPipeBind identity;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPMetadataServiceProxyCmdletPipeBind Identity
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

	protected override void InternalValidate()
	{
		if (Identity != null)
		{
			base.DataObject = Identity.Read();
			if (null == base.DataObject)
			{
				SkipProcessCurrentRecord();
			}
		}
	}

	protected override IEnumerable<MetadataWebServiceApplicationProxy> RetrieveDataObjects()
	{
		IEnumerable<MetadataWebServiceApplicationProxy> result = null;
		if (base.DataObject != null)
		{
			Collection<MetadataWebServiceApplicationProxy> collection = new Collection<MetadataWebServiceApplicationProxy>();
			collection.Add(base.DataObject);
			result = collection;
		}
		return result;
	}
}
