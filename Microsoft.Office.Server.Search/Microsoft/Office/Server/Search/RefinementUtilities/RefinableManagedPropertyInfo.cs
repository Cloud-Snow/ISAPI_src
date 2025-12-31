using System;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

[Serializable]
internal class RefinableManagedPropertyInfo : Microsoft.Office.Server.Search.RefinementUtilities.IndexedManagedPropertyInfo
{
	public decimal Entropy { get; set; }

	public decimal Score { get; set; }
}
