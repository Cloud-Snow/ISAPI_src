using System.Globalization;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class LogObj
{
	internal enum ELogType
	{
		OMLog,
		SweepLog,
		SyncLog,
		LanguageAndRegionSyncLog
	}

	private static int s_nLogObj;

	private long m_nLogObj;

	private string m_strName;

	private ELogType m_logType;

	private string m_waName;

	private string m_cdbName;

	private int m_perfmonInstanceHandle;

	internal int PerfmonInstanceHandle => m_perfmonInstanceHandle;

	internal ELogType LogType => m_logType;

	internal LogObj(ELogType logType, SPWebApplication wa, SPContentDatabase cdb, int perfmonInstanceHandle)
	{
		checked
		{
			s_nLogObj++;
			m_nLogObj = unchecked((long)s_nLogObj) * 1000000000L;
			m_strName = logType.ToString();
			m_logType = logType;
			m_waName = string.Concat(wa.Name, "(", wa.Id, ")");
			m_cdbName = string.Concat(cdb.Name, "(", cdb.Id, ")");
			m_perfmonInstanceHandle = perfmonInstanceHandle;
		}
	}

	private static string GetProfileLogString(UserProfile up)
	{
		string text = string.Empty;
		try
		{
			text = (string)up["AccountName"].Value;
		}
		catch
		{
		}
		return text + "(" + up.ID.ToString() + ")";
	}

	private static string GetSPUserLogString(SPUser user)
	{
		return user.LoginName + "(" + user.ID + ")";
	}

	internal string FormattedLog(UserProfile up, SPSite site, string strFormat, params object[] rgobj)
	{
		return FormattedLog(site, GetProfileLogString(up), strFormat, rgobj);
	}

	internal string FormattedLog(SPSite site, string strFormat, params object[] rgobj)
	{
		return FormattedLog(site, null, strFormat, rgobj);
	}

	internal string FormattedLog(string strFormat, params object[] rgobj)
	{
		return FormattedLog((SPSite)null, (string)null, strFormat, rgobj);
	}

	private string FormattedLog(SPSite site, string strUser, string strFormat, object[] rgobj)
	{
		if (rgobj != null && rgobj.Length > 0)
		{
			strFormat = string.Format(CultureInfo.InvariantCulture, strFormat, rgobj);
		}
		checked
		{
			m_nLogObj++;
			string text = string.Format(CultureInfo.InvariantCulture, "{0}{1} WebApp {2}, ContentDB {3}", m_strName, m_nLogObj, m_waName, m_cdbName);
			if (strUser != null)
			{
				return string.Format(CultureInfo.InvariantCulture, "{0}, Site {1}, User {2}: {3}", text, site.Url, strUser, strFormat);
			}
			if (site != null)
			{
				return string.Format(CultureInfo.InvariantCulture, "{0}, Site {1}: {2}", new object[3] { text, site.Url, strFormat });
			}
			return string.Format(CultureInfo.InvariantCulture, "{0}: {1}", new object[2] { text, strFormat });
		}
	}
}
