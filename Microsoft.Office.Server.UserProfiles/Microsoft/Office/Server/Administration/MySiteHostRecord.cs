using System;

namespace Microsoft.Office.Server.Administration;

internal struct MySiteHostRecord
{
	public Guid PartitionId { get; set; }

	public string CanonicalMySitePortalUrl { get; set; }
}
