using System;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal interface ISPFileStreamStoreDataSource
{
	long ContentAllocBsn { get; }

	SPBasePermissions EffectivePermMask { get; }

	int? UserId { get; }

	string UserName { get; }

	SPRbsCollectionId RbsCollectionId { get; }

	Guid DatabaseId { get; }

	Guid SiteId { get; }

	Guid DocId { get; }

	Guid ParentId { get; }

	int HistVersion { get; }

	SPFileLevel Level { get; }

	long OldStreamLength { get; }

	string ServerRelativeUrl { get; }

	int? ContentVersion { get; }

	bool FileExists { get; }

	SPFileStreamSchema StreamSchema { get; }

	SqlSession SqlSession { get; }

	bool DoesSupportPartition(byte partition);

	SPFileStreamStore CreateFileStreamStoreForContentAlloc(bool initiedFromNativeCode);

	long GetCurrentStoreBSN(byte partition);

	void UpdateBSN(long newCurrentStoreBSN, byte partition);
}
