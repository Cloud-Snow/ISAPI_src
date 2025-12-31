using System;

namespace Microsoft.SharePoint;

internal interface ISPFileSyncObject
{
	string ETag { get; }

	bool Exists { get; }

	SPListItem Item { get; }

	string Name { get; }

	SPFolder ParentFolder { get; }

	void MoveTo(string newUrl, string etagMatch, Guid originatorId, out string newETag);

	void SetProperty(object key, object value);

	void Update(string matchingETag, Guid originatorId, out string newETag);
}
