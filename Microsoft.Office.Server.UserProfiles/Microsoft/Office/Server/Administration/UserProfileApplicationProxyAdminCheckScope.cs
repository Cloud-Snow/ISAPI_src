using System;

namespace Microsoft.Office.Server.Administration;

internal class UserProfileApplicationProxyAdminCheckScope : IDisposable
{
	private bool m_Disposed;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxyAdminCheckScope m_Parent;

	private int m_NestingLevel;

	private readonly Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_Proxy;

	internal static Microsoft.Office.Server.Administration.UserProfileApplicationProxyAdminCheckScope Current => SPThreadContext.GetWithoutCreating<Microsoft.Office.Server.Administration.UserProfileApplicationProxyAdminCheckScope>();

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxyAdminCheckScope Parent => m_Parent;

	internal UserProfileApplicationProxyAdminCheckScope(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
	{
		m_Proxy = proxy;
		PushParent();
	}

	void IDisposable.Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (!m_Disposed)
		{
			OnDisposing();
		}
	}

	protected virtual void OnDisposing()
	{
		PopParent();
		m_Disposed = true;
	}

	private void PushParent()
	{
		m_Parent = Current;
		if (m_Parent != null)
		{
			m_NestingLevel = checked(m_Parent.m_NestingLevel + 1);
		}
		if (m_NestingLevel == 0)
		{
			m_Proxy.SetProfileAdminCheckCache();
		}
		SetScopeInContext(this);
	}

	private void PopParent()
	{
		SetScopeInContext(m_Parent);
		if (m_NestingLevel == 0)
		{
			m_Proxy.FlushProfileAdminCheckCache();
		}
	}

	private static void SetScopeInContext(Microsoft.Office.Server.Administration.UserProfileApplicationProxyAdminCheckScope scope)
	{
		SPThreadContext.Set(scope);
	}
}
