using System;
using System.Collections.Concurrent;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles;

internal static class ExchangeHostsCache
{
	private static ConcurrentDictionary<string, string> exchangeHosts = new ConcurrentDictionary<string, string>(StringComparer.OrdinalIgnoreCase);

	internal static string GetCacheStatus(string defaultEmail)
	{
		int count = exchangeHosts.Count;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "ExchangeHostsCache status: number of entries={0}", new object[1] { count }));
		string text = string.Empty;
		if (!string.IsNullOrEmpty(defaultEmail) && exchangeHosts.ContainsKey(defaultEmail))
		{
			text = exchangeHosts[defaultEmail];
		}
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ", default host cache['{0}']='{1}'", new object[2] { defaultEmail, text }));
		if (count >= 2)
		{
			int num = 0;
			int num2 = 10;
			foreach (string key in exchangeHosts.Keys)
			{
				if (num < num2 && !string.Equals(key, defaultEmail, StringComparison.OrdinalIgnoreCase))
				{
					stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ", cache['{0}']='{1}'", new object[2]
					{
						key,
						exchangeHosts[key]
					}));
					num = checked(num + 1);
					continue;
				}
				break;
			}
		}
		return stringBuilder.ToString();
	}

	internal static string GetExchangeHost(string email)
	{
		if (string.IsNullOrEmpty(email))
		{
			ULS.SendTraceTag(6394383u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.GetExchangeHost(), email is empty or null.");
			return string.Empty;
		}
		string value = string.Empty;
		exchangeHosts.TryGetValue(email, out value);
		return value;
	}

	internal static void Put(string email, string exchangeHostUrl)
	{
		if (string.IsNullOrEmpty(email) || string.IsNullOrEmpty(exchangeHostUrl))
		{
			ULS.SendTraceTag(6394384u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.Put(), Can't save exchange host, email and/or exchange host url are empty or null.");
			return;
		}
		string value = string.Empty;
		if (exchangeHosts.TryGetValue(email, out value))
		{
			if (exchangeHosts.TryUpdate(email, exchangeHostUrl, value))
			{
				ULS.SendTraceTag(6394385u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.Put(), Updated exchange host url {0} of user {1}.", exchangeHostUrl, email);
			}
			else
			{
				ULS.SendTraceTag(6394386u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.Put(), Failed to update exchange host url {0} of user {1}.", exchangeHostUrl, email);
			}
		}
		else if (exchangeHosts.TryAdd(email, exchangeHostUrl))
		{
			ULS.SendTraceTag(6394387u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.Put(), Added exchange host url {0} to user {1}.", exchangeHostUrl, email);
		}
		else
		{
			ULS.SendTraceTag(6394388u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.Put(), Failed to add exchange host url {0} for user {1} .", exchangeHostUrl, email);
		}
	}

	internal static bool Remove(string email)
	{
		bool flag = false;
		if (string.IsNullOrEmpty(email))
		{
			ULS.SendTraceTag(6394389u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.Remove(), Can't remove exchange host url, email is empty or null.");
		}
		else
		{
			string value = string.Empty;
			flag = exchangeHosts.TryRemove(email, out value);
			if (flag)
			{
				ULS.SendTraceTag(6394390u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.Remove(), Removed cached ExchangeHostUrl = {0} of User = {1}", value, email);
			}
		}
		return flag;
	}

	internal static bool IsExchangeHostCached(string email)
	{
		if (string.IsNullOrEmpty(email))
		{
			ULS.SendTraceTag(6394391u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostsCache.IsExchangeHostCached(), email is empty or null.");
			return false;
		}
		return exchangeHosts.ContainsKey(email);
	}
}
