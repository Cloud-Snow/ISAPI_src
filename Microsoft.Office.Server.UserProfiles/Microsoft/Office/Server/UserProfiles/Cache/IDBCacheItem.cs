using System;

namespace Microsoft.Office.Server.UserProfiles.Cache;

internal interface IDBCacheItem : IDisposable
{
	object PrimaryKey { get; }

	Guid PartitionID { get; }

	object OtherPrimaryKey { get; }

	void InitializeAfterEmptyCreate(Microsoft.Office.Server.UserProfiles.Cache.IDBCache idbCache);
}
