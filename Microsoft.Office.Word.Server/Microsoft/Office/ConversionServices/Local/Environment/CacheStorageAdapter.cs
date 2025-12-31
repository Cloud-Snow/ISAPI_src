using System;
using System.IO;
using Microsoft.Office.Web.Common.EnvironmentAdapters;

namespace Microsoft.Office.ConversionServices.Local.Environment;

internal sealed class CacheStorageAdapter : ICacheStorage
{
	internal CacheStorageAdapter()
	{
	}

	AddFileToCacheResult ICacheStorage.AddFileToCache(BaseDocument baseDoc, Guid variation, Stream inputStream)
	{
		Log.ShipAssertTag(1832020850u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	IAsyncResult ICacheStorage.BeginAddFileToCache(BaseDocument baseDoc, Guid variation, Stream inputStream, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832020851u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	IAsyncResult ICacheStorage.BeginReadRange(CacheFile file, Stream outputStream, long startOfRange, int bytesToRead, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832020852u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	AddFileToCacheResult ICacheStorage.EndAddFileToCache(IAsyncResult asyncResult)
	{
		Log.ShipAssertTag(1832020853u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	ReadRangeResult ICacheStorage.EndReadRange(IAsyncResult asyncResult)
	{
		Log.ShipAssertTag(1832020854u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	CacheFile ICacheStorage.FindFileInCache(BaseDocument baseDoc, Guid variation)
	{
		Log.ShipAssertTag(1832020855u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}
}
