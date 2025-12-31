using System;
using System.Collections.Generic;
using System.IO;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

internal interface IResourceStoreOperations
{
	void Upload(string path, Stream resource);

	Stream Download(string path);

	void Delete(string path);

	DateTime GetTimeStamp(string path);

	bool Exists(string path);

	IList<ResourceInfo> ListResources(string path);
}
