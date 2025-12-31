using System.Globalization;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPS2SMonitor : Microsoft.Office.Server.UserProfiles.ScopedRequestSingleton
{
	protected const string SingletonKeyName = "SPS2SMonitor";

	private Microsoft.Office.Server.UserProfiles.SPS2SAppContext.SPS2SAppContextStatistics m_statistics;

	private SPMonitoredScope m_monitoredScope;

	public string Name
	{
		get
		{
			return m_scopeName;
		}
		set
		{
			m_monitoredScope.Name = (m_scopeName = value);
		}
	}

	public SPS2SMonitor(string name, params string[] args)
		: this(string.Format(CultureInfo.InvariantCulture, name, args))
	{
	}

	public SPS2SMonitor(string name)
		: base("SPS2SMonitor", name)
	{
		if (m_isRoot)
		{
			m_statistics = Microsoft.Office.Server.UserProfiles.SPS2SAppContext.Current.Statistics;
		}
		string requestProperty = Microsoft.Office.Server.UserProfiles.SPS2SAppUtility.GetRequestProperty("SourceID");
		m_monitoredScope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "S2SMonitor: {0}; {1}", new object[2] { name, requestProperty }));
	}

	protected override void Dispose(bool isDisposing)
	{
		base.Dispose(isDisposing);
		if (m_isRoot && m_statistics != null)
		{
			m_statistics.LogAndReset();
		}
		m_monitoredScope.Dispose();
	}
}
