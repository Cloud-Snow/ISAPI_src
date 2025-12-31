using System.Collections;
using System.IO;

namespace Microsoft.SharePoint;

internal interface ISPFileAlternateStreamSource
{
	SPFileLevel Level { get; }

	int HistoricalVersion { get; }

	string ETag { get; }

	string ContentTag { get; }

	string ServerRelativeUrl { get; }

	SPWeb Web { get; }

	Hashtable Properties { get; }

	Stream OpenBinaryStream(SPOpenBinaryOptions options, out string etag, out string contentTag);
}
