using System;

namespace Microsoft.Office.Server.Search.EmailDigest.Common;

public class TenantCacheBase : IDisposable
{
	internal Microsoft.Office.Server.Search.EmailDigest.Common.DelveIcon DelveIconCache { get; set; }

	internal string DelveUserPath { get; set; }

	public TenantCacheBase()
	{
		DelveIconCache = new Microsoft.Office.Server.Search.EmailDigest.Common.DelveIcon();
	}

	public void Dispose()
	{
		if (DelveIconCache != null && DelveIconCache.Data != null)
		{
			DelveIconCache.Data.Dispose();
		}
	}
}
