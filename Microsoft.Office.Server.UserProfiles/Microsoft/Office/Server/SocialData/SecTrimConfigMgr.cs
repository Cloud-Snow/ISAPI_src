using System;
using Microsoft.Office.Server.Administration;

namespace Microsoft.Office.Server.SocialData;

internal class SecTrimConfigMgr
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UPAProxy;

	private TimeSpan m_MaxCacheTTL;

	private TimeSpan m_NonAuthoritativeAccessTTL;

	private TimeSpan m_ThrottledTTL;

	private int m_MaxRetryCount = -1;

	private int m_MaxNumberOfCacheDataItems = -1;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy UPAProxy
	{
		get
		{
			if (null == m_UPAProxy)
			{
				throw new InvalidOperationException("Null m_UPAProxy");
			}
			return m_UPAProxy;
		}
	}

	internal SecTrimConfigMgr(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
	{
		m_UPAProxy = upaProxy;
	}

	internal int AuthoritativeAccessTTLMinutes()
	{
		return UPAProxy.SecTrimCacheMaxTTLMinutes;
	}

	internal int NonAuthoritativeAccessTTLMinutes()
	{
		return UPAProxy.SecTrimCacheNonAuthoritativeAccessTTLMinutes;
	}

	internal int ThrottledTTLMinutes()
	{
		return UPAProxy.SecTrimCacheThrottledTTLMinutes;
	}

	internal TimeSpan MaxCacheTTL()
	{
		if (m_MaxCacheTTL <= TimeSpan.Zero)
		{
			m_MaxCacheTTL = TimeSpan.FromMinutes(UPAProxy.SecTrimCacheMaxTTLMinutes);
		}
		return m_MaxCacheTTL;
	}

	internal TimeSpan AuthoritativeAccessTTL()
	{
		return MaxCacheTTL();
	}

	internal TimeSpan NonAuthoritativeAccessTTL()
	{
		if (m_NonAuthoritativeAccessTTL <= TimeSpan.Zero)
		{
			m_NonAuthoritativeAccessTTL = TimeSpan.FromMinutes(UPAProxy.SecTrimCacheNonAuthoritativeAccessTTLMinutes);
		}
		return m_NonAuthoritativeAccessTTL;
	}

	internal TimeSpan ThrottledTTL()
	{
		if (m_ThrottledTTL <= TimeSpan.Zero)
		{
			m_ThrottledTTL = TimeSpan.FromMinutes(UPAProxy.SecTrimCacheThrottledTTLMinutes);
		}
		return m_ThrottledTTL;
	}

	internal int MaxRetryCount()
	{
		if (m_MaxRetryCount <= 0)
		{
			m_MaxRetryCount = UPAProxy.SecTrimCacheMaxRetryCount;
		}
		return m_MaxRetryCount;
	}

	internal int MaxNumberOfCacheDataItems()
	{
		if (m_MaxNumberOfCacheDataItems <= 0)
		{
			m_MaxNumberOfCacheDataItems = UPAProxy.SecTrimCacheMaxNumberOfDataItems;
		}
		return m_MaxNumberOfCacheDataItems;
	}

	internal bool CacheEnabled()
	{
		return UPAProxy.SecTrimCacheEnabled;
	}

	internal bool SecTrimOptimizationsEnabled()
	{
		return UPAProxy.SecTrimOptimizationsEnabled;
	}
}
