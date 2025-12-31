using System;
using System.Collections.Generic;

namespace AbsBlobStore;

internal class AbsBlobStoreInfo
{
	public ABSHostConfig GetHostRuntimeConfig(Guid CorrelationId)
	{
		return null;
	}

	public void WriteBlobs(string partitionKey, IList<AbsBlobInfo> blobInfos, RequestInfo requestInfo)
	{
	}
}
