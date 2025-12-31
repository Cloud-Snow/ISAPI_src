using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles;

internal abstract class ScopedRequestSingleton : IDisposable
{
	protected string m_scopeName;

	protected bool m_isRoot;

	protected string m_singletonKeyName;

	public ScopedRequestSingleton(string keyName, string name, params string[] args)
		: this(keyName, string.Format(CultureInfo.InvariantCulture, name, args))
	{
	}

	public ScopedRequestSingleton(string keyName, string name)
	{
		m_singletonKeyName = keyName;
		m_scopeName = name;
		if (SPThreadContext.Get(m_singletonKeyName) == null)
		{
			SPThreadContext.Set(m_singletonKeyName, this);
			m_isRoot = true;
			ULS.SendTraceTag(1902153u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScopedRequestSingleton: Created root singleton: " + m_scopeName);
		}
	}

	public T GetSingleton<T>() where T : class
	{
		return GetSingleton<T>(m_singletonKeyName);
	}

	public static T GetSingleton<T>(string keyName) where T : class
	{
		return SPThreadContext.Get(keyName) as T;
	}

	public void Dispose()
	{
		if (this == SPThreadContext.Get(m_singletonKeyName))
		{
			SPThreadContext.Set(m_singletonKeyName, null);
		}
		ULS.SendTraceTag(1902154u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ScopedRequestSingleton: Ending root singleton: " + m_scopeName);
		Dispose(isDisposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool isDisposing)
	{
	}
}
