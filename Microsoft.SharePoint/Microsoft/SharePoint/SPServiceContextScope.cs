using System;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SPServiceContextScope : IDisposable
{
	[ThreadStatic]
	internal static SPServiceContextScope CurrentScope;

	private SPServiceContext m_CurrentContext;

	private bool m_SetCorrelationId;

	private Thread m_Thread;

	private SPServiceContextScope m_OriginalScope;

	internal SPServiceContext Context => m_CurrentContext;

	public SPServiceContextScope(SPServiceContext context)
	{
		if (null == context)
		{
			throw new ArgumentNullException("context");
		}
		PushContext(context);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		PopContext();
	}

	private void PushContext(SPServiceContext context)
	{
		m_OriginalScope = CurrentScope;
		m_Thread = Thread.CurrentThread;
		m_CurrentContext = context;
		CurrentScope = this;
		if (Guid.Empty != m_CurrentContext.CorrelationId && m_CurrentContext.CorrelationId != ULS.CorrelationGet())
		{
			ULS.CorrelationStart(m_CurrentContext.CorrelationId);
			m_SetCorrelationId = true;
		}
	}

	private void PopContext()
	{
		if (Thread.CurrentThread != m_Thread)
		{
			throw new InvalidOperationException(SPResource.GetString("ServiceContextScopeDisposedOnDifferentThread"));
		}
		if (this != CurrentScope)
		{
			throw new InvalidOperationException(SPResource.GetString("ServiceContextScopeDisposedOutOfOrder"));
		}
		if (m_CurrentContext != SPServiceContext.Current)
		{
			throw new InvalidOperationException(SPResource.GetString("ServiceContextDoesNotMatchScope"));
		}
		if (m_SetCorrelationId)
		{
			ULS.CorrelationEnd();
		}
		CurrentScope = m_OriginalScope;
	}
}
