using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Security.Principal;
using System.ServiceModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Utilities;

namespace Microsoft.Office.Server.Search.Encryption;

internal class CertificateCache
{
	private const int CacheSize = 100;

	private static readonly long CacheLifeTime = (long)TimeSpan.FromHours(6.0).TotalMilliseconds;

	private readonly Microsoft.Office.Server.Search.Administration.Utilities.TimedMemoryCache<string, List<byte[]>> cache;

	private readonly ISearchServiceApplication proxy;

	private readonly Stopwatch stopWatch = Stopwatch.StartNew();

	internal CertificateCache(ISearchServiceApplication proxy)
	{
		cache = new Microsoft.Office.Server.Search.Administration.Utilities.TimedMemoryCache<string, List<byte[]>>(100, CacheLifeTime);
		this.proxy = proxy;
	}

	internal IList<byte[]> Lookup(Guid tenant)
	{
		string key = tenant.ToString();
		Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<string, List<byte[]>> cacheEntry = cache.Get(key, stopWatch.ElapsedMilliseconds);
		if (cacheEntry == null)
		{
			List<byte[]> list = new List<byte[]>();
			if (proxy == null)
			{
				ULS.SendTraceTag(7124251u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push CertificateCache: Missing Proxy for '{0}'", GetCurrentUserString());
			}
			else
			{
				list = new List<byte[]>(proxy.ValidContentEncryptionCertificates(tenant));
				ULS.SendTraceTag(7124252u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push CertificateCache: Read '{0}' certificates for tenant '{1}' from SSA Proxy for '{2}'", list.Count, tenant, GetCurrentUserString());
			}
			cacheEntry = cache.Update(key, list, stopWatch.ElapsedMilliseconds);
		}
		ULS.SendTraceTag(7124253u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push CertificateCache: Found '{0}' certificates for tenant '{1}', {2} secs old for '{3}'", cacheEntry.Value.Count, tenant, (cacheEntry.Created - stopWatch.ElapsedMilliseconds) / 1000, GetCurrentUserString());
		return cacheEntry.Value;
	}

	private static string GetCurrentUserString()
	{
		string arg = string.Empty;
		if (ServiceSecurityContext.Current != null && ServiceSecurityContext.Current.WindowsIdentity != null && ServiceSecurityContext.Current.WindowsIdentity.Name != null)
		{
			arg = ServiceSecurityContext.Current.WindowsIdentity.Name;
		}
		string arg2 = string.Empty;
		if (WindowsIdentity.GetCurrent() != null && WindowsIdentity.GetCurrent().Name != null)
		{
			arg2 = WindowsIdentity.GetCurrent().Name;
		}
		string arg3 = string.Empty;
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCurrentUserName() != null)
		{
			arg3 = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCurrentUserName();
		}
		return $"[{arg}][{arg2}][{arg3}]";
	}
}
