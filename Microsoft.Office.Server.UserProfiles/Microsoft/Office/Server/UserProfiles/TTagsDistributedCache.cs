using System;
using System.Runtime.Remoting.Messaging;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.DistributedCaching;
using Microsoft.SharePoint.DistributedCaching.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class TTagsDistributedCache : SPDistributedCache
{
	internal class ObjectStateForAsync
	{
		public string Key;

		public long Ticks;

		public ObjectStateForAsync(string key, long ticks)
		{
			Key = key;
			Ticks = ticks;
		}
	}

	internal delegate void PutDelegate(string key, object value);

	private const string TTagsDistributedCacheName = "TTagsDistributedCache";

	private static readonly TimeSpan MinimumTimeBetweenRetries = TimeSpan.FromMinutes(5.0);

	private static DateTime s_dtLastTry = DateTime.MinValue;

	private static Microsoft.Office.Server.UserProfiles.TTagsDistributedCache s_ttdc = null;

	internal override Type ClassType => GetType();

	internal static Microsoft.Office.Server.UserProfiles.TTagsDistributedCache GetTTagsDistributedCache()
	{
		if (s_ttdc != null)
		{
			return s_ttdc;
		}
		if (DateTime.UtcNow - s_dtLastTry > MinimumTimeBetweenRetries)
		{
			try
			{
				s_dtLastTry = DateTime.UtcNow;
				TimeSpan timeToLive = new TimeSpan(0, 15, 0);
				s_ttdc = new Microsoft.Office.Server.UserProfiles.TTagsDistributedCache(timeToLive);
				if (s_ttdc != null)
				{
					string key = "dummyKey";
					string text = "dummyValue";
					s_ttdc.Put(key, text);
					string text2 = s_ttdc.GetObject(key) as string;
					if (text != text2)
					{
						s_ttdc = null;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2388447u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TTagsDistributedCache.GetTTagsDistributedCache - exception creating TTagsDistributedCache: " + ex.ToString());
				s_ttdc = null;
			}
		}
		return s_ttdc;
	}

	private TTagsDistributedCache(TimeSpan timeToLive)
		: base("TTagsDistributedCache", timeToLive, SPDistributedCacheContainerType.DistributedSearchCache, encryptData: false)
	{
	}

	internal object Get(string key)
	{
		try
		{
			return base.GetObject(key);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2409803u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TTagsDistributedCache.Get: " + ex.ToString());
			s_ttdc = null;
			s_dtLastTry = DateTime.MinValue;
			return null;
		}
	}

	internal override SPDataCacheItemVersion Put(string key, object value)
	{
		return base.Put(key, value);
	}

	public IAsyncResult PutAsynchronous(string key, object value)
	{
		AsyncCallback callback = PutAsyncCallBack;
		PutDelegate putDelegate = PutAction;
		long ticks = DateTime.UtcNow.Ticks;
		ULS.SendTraceTag(2371870u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TTagsDistributedCache::Put () - Starting async put for key = '{0}', Timestamp ticks = '{1}", key, ticks);
		return putDelegate.BeginInvoke(key, value, callback, new ObjectStateForAsync(key, ticks));
	}

	private void PutAction(string key, object value)
	{
		try
		{
			Put(key, value);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2371871u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "TTagsDistributedCache::PutAction() - Failed due to exception = '{0}'", ex.ToString());
		}
	}

	private void PutAsyncCallBack(IAsyncResult result)
	{
		string text = string.Empty;
		long ticks = DateTime.MinValue.Ticks;
		if (!(result is AsyncResult asyncResult))
		{
			return;
		}
		if (asyncResult.AsyncState is ObjectStateForAsync objectStateForAsync)
		{
			text = objectStateForAsync.Key;
			ticks = objectStateForAsync.Ticks;
		}
		else
		{
			ULS.SendTraceTag(2371872u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TTagsDistributedCache::PutAsyncCallBack () - Unable to obtain the  ObjectStateForAsync sent to Async");
		}
		if (asyncResult.AsyncDelegate is PutDelegate putDelegate)
		{
			try
			{
				putDelegate.EndInvoke(result);
				ULS.SendTraceTag(2371873u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "TTagsDistributedCache::PutAsyncCallBack () - Completing async put for key = '{0}', Timestamp ticks = '{1}'", text, ticks);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2371874u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "DistributedSearchResultsCache::PutAsyncCallBack() - Async put for key = '{0}', Timestamp ticks = '{1}'. Failed due to exception = '{2}'", text, ticks, ex.ToString());
			}
		}
	}
}
