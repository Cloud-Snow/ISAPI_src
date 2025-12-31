using System;
using System.Collections;

namespace Microsoft.Office.Server.UserProfiles.Cache;

internal interface IDBCacheSearchCriteria : IDisposable
{
	string SearchColumn { get; }

	Guid PartitionID { get; }

	Guid CorrelationID { get; }

	IList SearchList { get; }
}
