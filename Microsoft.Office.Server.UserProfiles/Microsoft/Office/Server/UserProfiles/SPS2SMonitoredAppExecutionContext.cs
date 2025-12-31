using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPS2SMonitoredAppExecutionContext : Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContext
{
	private Microsoft.Office.Server.UserProfiles.SPS2SMonitor m_monitor;

	public SPS2SMonitoredAppExecutionContext(string name)
		: this(name, SPServiceContext.Current, null)
	{
	}

	public SPS2SMonitoredAppExecutionContext(string name, SPServiceContext serviceContext, SPUserToken userToken)
		: base(serviceContext, userToken)
	{
		Initialize(name);
	}

	public SPS2SMonitoredAppExecutionContext(string name, Uri url)
		: this(name, url, SPServiceContext.Current, null)
	{
	}

	public SPS2SMonitoredAppExecutionContext(string name, Uri url, SPServiceContext serviceContext, SPUserToken userToken)
		: base(url, serviceContext, userToken)
	{
		Initialize(name);
	}

	public SPS2SMonitoredAppExecutionContext(string name, UserProfile profile)
		: this(name, profile, SPServiceContext.Current, null)
	{
	}

	public SPS2SMonitoredAppExecutionContext(string name, UserProfile profile, SPServiceContext serviceContext, SPUserToken userToken)
		: base(profile, null, serviceContext, userToken)
	{
		Initialize(name);
	}

	public SPS2SMonitoredAppExecutionContext(string name, UserProfile profile, SPWeb web)
		: this(name, profile, web, SPServiceContext.Current, null)
	{
	}

	public SPS2SMonitoredAppExecutionContext(string name, UserProfile profile, SPWeb web, SPServiceContext serviceContext, SPUserToken userToken)
		: base(profile, web, serviceContext, userToken)
	{
		Initialize(name);
	}

	protected void Initialize(string name)
	{
		m_monitor = new Microsoft.Office.Server.UserProfiles.SPS2SMonitor(name);
	}

	public override string GetExceptionLogText(Exception e, string errorDescription, params object[] arguments)
	{
		return m_monitor.Name + " : " + base.GetExceptionLogText(e, errorDescription, arguments);
	}

	public override void Dispose()
	{
		m_monitor.Dispose();
		base.Dispose();
	}
}
