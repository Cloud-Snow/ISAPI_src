using System.Collections;
using System.Collections.Generic;
using System.DirectoryServices;

namespace Microsoft.SharePoint.Administration;

internal class SPIisApplicationPoolCollection : SPMetabaseObject, IEnumerable<SPIisApplicationPool>, IEnumerable
{
	protected override string SchemaClassName => "IIsApplicationPools";

	public SPIisApplicationPoolCollection(SPIisService parent)
		: base(parent, "AppPools")
	{
	}

	public IEnumerator<SPIisApplicationPool> GetEnumerator()
	{
		foreach (DirectoryEntry pool in base.CurrentDirectoryEntry.Children)
		{
			yield return new SPIisApplicationPool(pool.Name);
		}
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		foreach (DirectoryEntry pool in base.CurrentDirectoryEntry.Children)
		{
			yield return new SPIisApplicationPool(pool.Name);
		}
	}
}
