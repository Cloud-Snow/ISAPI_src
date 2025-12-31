using System;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

internal sealed class SecTrimAccessCacheEntity
{
	internal enum SourceType
	{
		UnInitialized,
		Cache,
		SecTrimProvider,
		External
	}

	private Microsoft.Office.Server.SocialData.SecTrimConfigMgr m_SecTrimConfigMgr;

	private SecTrimAccessCacheData m_SecTrimAccessCacheData;

	private Microsoft.Office.Server.SocialData.SecTrimConfigMgr SecTrimConfigMgr
	{
		get
		{
			if (m_SecTrimConfigMgr == null)
			{
				throw new InvalidOperationException("Null SecTrimConfigMgr");
			}
			return m_SecTrimConfigMgr;
		}
		set
		{
			m_SecTrimConfigMgr = value;
		}
	}

	internal bool Updated { get; set; }

	internal bool UserReferenced { get; set; }

	internal SourceType Source { get; set; }

	internal SecTrimAccessCacheData CacheData
	{
		get
		{
			if (m_SecTrimAccessCacheData != null)
			{
				return m_SecTrimAccessCacheData;
			}
			return new SecTrimAccessCacheData();
		}
		set
		{
			m_SecTrimAccessCacheData = value;
		}
	}

	internal SecTrimAccessCacheData.AccessStateType AccessState => CacheData.AccessState;

	internal SecTrimAccessCacheData.AccessTTLType AccessTTL => CacheData.AccessTTL;

	internal SecTrimAccessCacheEntity(SecTrimAccessCacheData secTrimSecTrimAccessCacheData)
		: this(null, secTrimSecTrimAccessCacheData, SourceType.UnInitialized)
	{
	}

	internal SecTrimAccessCacheEntity(Microsoft.Office.Server.SocialData.SecTrimConfigMgr secTrimConfigMgr, SecTrimAccessCacheData secTrimSecTrimAccessCacheData, SourceType source)
	{
		if (secTrimSecTrimAccessCacheData == null)
		{
			throw new ArgumentNullException("secTrimSecTrimAccessCacheData");
		}
		SecTrimConfigMgr = secTrimConfigMgr;
		SetCacheData(secTrimSecTrimAccessCacheData);
		Source = source;
		if (source == SourceType.SecTrimProvider || source == SourceType.External)
		{
			UserReferenced = true;
		}
	}

	private void ValidateCacheData(SecTrimAccessCacheData secTrimSecTrimAccessCacheData)
	{
		if (secTrimSecTrimAccessCacheData == null)
		{
			throw new ArgumentNullException("secTrimSecTrimAccessCacheData");
		}
		string name = "SecTrimAccessCacheEntity.ValidateCacheData( [" + secTrimSecTrimAccessCacheData.Url + "] )";
		using (new SPMonitoredScope(name))
		{
			if (secTrimSecTrimAccessCacheData == null)
			{
				throw new ArgumentNullException("secTrimSecTrimAccessCacheData");
			}
			if (string.IsNullOrWhiteSpace(secTrimSecTrimAccessCacheData.Url))
			{
				throw new InvalidOperationException("Url");
			}
			if (secTrimSecTrimAccessCacheData.AccessAuthority == SecTrimAccessCacheData.AccessAuthorityType.UnInitialized)
			{
				throw new InvalidOperationException("AccessAuthority");
			}
			if (secTrimSecTrimAccessCacheData.AccessState == SecTrimAccessCacheData.AccessStateType.UnInitialized)
			{
				throw new InvalidOperationException("AccessState");
			}
			if (secTrimSecTrimAccessCacheData.AccessTTL == SecTrimAccessCacheData.AccessTTLType.UnInitialized)
			{
				throw new InvalidOperationException("AccessTTL");
			}
			_ = secTrimSecTrimAccessCacheData.LastUpdateTime;
			if (secTrimSecTrimAccessCacheData.BackoffCnt < 0 || secTrimSecTrimAccessCacheData.BackoffCnt > SecTrimConfigMgr.MaxRetryCount())
			{
				throw new InvalidOperationException("BackoffCnt");
			}
		}
	}

	private void SetCacheData(SecTrimAccessCacheData secTrimSecTrimAccessCacheData)
	{
		ValidateCacheData(secTrimSecTrimAccessCacheData);
		CacheData = secTrimSecTrimAccessCacheData;
	}

	internal SecTrimAccessCacheData GetCacheData()
	{
		ValidateCacheData(CacheData);
		return CacheData;
	}

	internal Uri GetURI()
	{
		return MBUtilities.StringToUri(CacheData.Url);
	}

	private string DumpCacheData()
	{
		return DumpCacheData(GetCacheData());
	}

	private static string DumpCacheData(SecTrimAccessCacheData secTrimSecTrimAccessCacheData)
	{
		StringBuilder stringBuilder = new StringBuilder();
		string text = null;
		text = ((!string.IsNullOrWhiteSpace(secTrimSecTrimAccessCacheData.Url)) ? secTrimSecTrimAccessCacheData.Url.ToString(CultureInfo.CurrentCulture) : "null");
		stringBuilder.Append("   Url:\t" + text + "\r\n");
		text = secTrimSecTrimAccessCacheData.AccessState.ToString();
		stringBuilder.Append("   AccessState:\t" + text + "\r\n");
		text = secTrimSecTrimAccessCacheData.AccessTTL.ToString();
		stringBuilder.Append("   AccessTTL:\t" + text + "\r\n");
		text = secTrimSecTrimAccessCacheData.BackoffCnt.ToString(CultureInfo.CurrentCulture);
		stringBuilder.Append("   BackoffCnt:\t" + text + "\r\n");
		_ = secTrimSecTrimAccessCacheData.LastUpdateTime;
		text = secTrimSecTrimAccessCacheData.LastUpdateTime.ToString();
		stringBuilder.Append("   LastUpdateTime:\t" + text + "\r\n");
		return stringBuilder.ToString();
	}

	private double MapAccessTTLValue()
	{
		return CacheData.AccessTTL switch
		{
			SecTrimAccessCacheData.AccessTTLType.Long => SecTrimConfigMgr.AuthoritativeAccessTTLMinutes(), 
			SecTrimAccessCacheData.AccessTTLType.Medium => SecTrimConfigMgr.NonAuthoritativeAccessTTLMinutes(), 
			SecTrimAccessCacheData.AccessTTLType.Short => SecTrimConfigMgr.ThrottledTTLMinutes(), 
			_ => throw new InvalidOperationException("accessTTLType"), 
		};
	}

	internal bool HasAccessExpired()
	{
		using (new SPMonitoredScope("SecTrimAccessCacheEntity.HasAccessExpired"))
		{
			double value = MapAccessTTLValue();
			TimeSpan timeSpan = CacheData.LastUpdateTime.AddMinutes(value).Subtract(DateTime.UtcNow);
			if (timeSpan < TimeSpan.Zero)
			{
				ULS.SendTraceTag(1642654u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SecTrimAccessCacheEntity.HasAccessExpired: ExpiredAccessTTL - URI [{0}]", DumpCacheData());
				return true;
			}
			return false;
		}
	}

	internal bool DoUpdateExpiredEntity()
	{
		try
		{
			if (HasAccessExpired())
			{
				DoStateProcessing();
				return true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1642655u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SecTrimAccessCacheEntity.DoUpdateExpiredEntity: Exception [{0}]", ex);
		}
		return false;
	}

	private void DoStateProcessing()
	{
		using (new SPMonitoredScope("SecTrimAccessCacheEntity.DoStateProcessing"))
		{
			switch (CacheData.AccessState)
			{
			case SecTrimAccessCacheData.AccessStateType.Access:
				DoStateProcessing_Access();
				break;
			case SecTrimAccessCacheData.AccessStateType.NoAccess:
				DoStateProcessing_NoAccess();
				break;
			case SecTrimAccessCacheData.AccessStateType.Indeterminate:
				DoStateProcessing_Indeterminate();
				break;
			default:
				throw new InvalidOperationException("accessTTLType");
			}
			Updated = true;
		}
	}

	private void DoStateProcessing_Access()
	{
		CacheData.AccessState = SecTrimAccessCacheData.AccessStateType.Access;
		CacheData.AccessTTL = SecTrimAccessCacheData.AccessTTLType.Long;
		CacheData.BackoffCnt = 0;
		CacheData.LastUpdateTime = DateTime.UtcNow;
	}

	private void DoStateProcessing_NoAccess()
	{
		CacheData.AccessState = SecTrimAccessCacheData.AccessStateType.NoAccess;
		CacheData.AccessTTL = SecTrimAccessCacheData.AccessTTLType.Long;
		CacheData.BackoffCnt = 0;
		CacheData.LastUpdateTime = DateTime.UtcNow;
	}

	private void DoStateProcessing_Indeterminate()
	{
		checked
		{
			CacheData.BackoffCnt++;
			CacheData.LastUpdateTime = DateTime.UtcNow;
			if (CacheData.BackoffCnt >= SecTrimConfigMgr.MaxRetryCount())
			{
				DoStateProcessing_NoAccess();
			}
		}
	}
}
