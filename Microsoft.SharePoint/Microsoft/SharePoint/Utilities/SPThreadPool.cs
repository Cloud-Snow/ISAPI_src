using System;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.Threading;
using System.Web.Configuration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Provides access to methods for queuing a method for execution by using the identity of a remote user or a specified user token.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPThreadPool
{
	private struct ImpersonatedCallbackParam
	{
		public WaitCallback Method;

		public object Param;

		public SPUserToken Token;

		public WindowsIdentity Identity;
	}

	private class WrapperState
	{
		internal OperationContext OperationContext;

		internal SPServiceContext SPServiceContext;

		internal WaitCallback WaitCallback;

		internal object InnerState;

		internal IPrincipal ThreadPrincipal;
	}

	/// <summary>Queues a method for execution by using the identity of the remote user.</summary>
	/// <returns>true if the method is successfully queued; otherwise, false.</returns>
	/// <param name="callback">A <see cref="T:System.Threading." /><see cref="WaitCallback" /> delegate that represents the method to execute.</param>
	/// <param name="state">An object that contains data to be used by the method. </param>
	public static bool QueueUserWorkItemWithImpersonation(WaitCallback callback, object state)
	{
		if (callback == null)
		{
			throw new ArgumentNullException();
		}
		ImpersonatedCallbackParam impersonatedCallbackParam = default(ImpersonatedCallbackParam);
		impersonatedCallbackParam.Method = callback;
		impersonatedCallbackParam.Param = state;
		impersonatedCallbackParam.Token = null;
		impersonatedCallbackParam.Identity = ((SPSecurity.AuthenticationMode == AuthenticationMode.Windows) ? WindowsIdentity.GetCurrent() : null);
		return ThreadPool.QueueUserWorkItem(WaitCallbackWrapper, impersonatedCallbackParam);
	}

	internal static bool QueueServiceRequestWorkItem(WaitCallback callback, object state)
	{
		WrapperState serviceRequestWrapperState = GetServiceRequestWrapperState(callback, state);
		return QueueUserWorkItemWithImpersonation(SetContextAndDoWorkItem, serviceRequestWrapperState);
	}

	internal static bool QueueUserWorkItemWithCurrentContext(WaitCallback callback, object state, SPUserToken userToken)
	{
		WrapperState serviceRequestWrapperState = GetServiceRequestWrapperState(callback, state);
		serviceRequestWrapperState.OperationContext = null;
		return QueueUserWorkItemWithUserToken(SetContextAndDoWorkItem, serviceRequestWrapperState, userToken);
	}

	/// <summary>Queues a method for execution by using the specified user token.</summary>
	/// <returns>true if the method is successfully queued; otherwise, false.</returns>
	/// <param name="callback">A <see cref="T:System.Threading." /><see cref="WaitCallback" /> delegate that represents the method to execute.</param>
	/// <param name="state">An object that contains data to be used by the method. </param>
	/// <param name="token">An <see cref="T:Microsoft.SharePoint.SPUserToken" /> object that represents the token that identifies the authentication process applied to a user.</param>
	public static bool QueueUserWorkItemWithUserToken(WaitCallback callback, object state, SPUserToken token)
	{
		if (callback == null)
		{
			throw new ArgumentNullException();
		}
		if (token == null)
		{
			throw new ArgumentNullException();
		}
		ImpersonatedCallbackParam impersonatedCallbackParam = default(ImpersonatedCallbackParam);
		impersonatedCallbackParam.Method = callback;
		impersonatedCallbackParam.Param = state;
		impersonatedCallbackParam.Token = token;
		impersonatedCallbackParam.Identity = null;
		return ThreadPool.QueueUserWorkItem(WaitCallbackWrapper, impersonatedCallbackParam);
	}

	internal static void RunAsyncWorkItemWithImpersonation(WaitCallback workItemCallback, object workItemState, TimerCallback timerCallback, object timerState, int timerPeriod)
	{
		if (workItemCallback == null)
		{
			throw new ArgumentNullException();
		}
		ImpersonatedCallbackParam param = default(ImpersonatedCallbackParam);
		param.Method = workItemCallback;
		param.Param = workItemState;
		param.Token = null;
		param.Identity = ((SPSecurity.AuthenticationMode == AuthenticationMode.Windows) ? WindowsIdentity.GetCurrent() : null);
		RunAsyncWorkItem(param, timerCallback, timerState, timerPeriod);
	}

	internal static void RunAsyncWorkItemWithUserToken(WaitCallback workItemCallback, object workItemState, TimerCallback timerCallback, object timerState, int timerPeriod, SPUserToken token)
	{
		if (workItemCallback == null)
		{
			throw new ArgumentNullException();
		}
		if (token == null)
		{
			throw new ArgumentNullException();
		}
		ImpersonatedCallbackParam param = default(ImpersonatedCallbackParam);
		param.Method = workItemCallback;
		param.Param = workItemState;
		param.Token = token;
		param.Identity = null;
		RunAsyncWorkItem(param, timerCallback, timerState, timerPeriod);
	}

	private static void RunAsyncWorkItem(ImpersonatedCallbackParam param, TimerCallback timerCallback, object timerState, int timerPeriod)
	{
		WaitCallback waitCallback = WaitCallbackWrapper;
		IAsyncResult asyncResult = null;
		try
		{
			asyncResult = waitCallback.BeginInvoke(param, null, null);
			if (timerCallback != null && timerPeriod > 0)
			{
				while (!asyncResult.AsyncWaitHandle.WaitOne(timerPeriod, exitContext: false))
				{
					timerCallback(timerState);
				}
			}
		}
		finally
		{
			if (waitCallback != null && asyncResult != null)
			{
				waitCallback.EndInvoke(asyncResult);
			}
		}
	}

	private static void WaitCallbackWrapper(object state)
	{
		ImpersonatedCallbackParam impersonatedCallbackParam = (ImpersonatedCallbackParam)state;
		try
		{
			if (impersonatedCallbackParam.Token != null)
			{
				SPSecurity.RunAsUser(impersonatedCallbackParam.Token, bResetContext: true, impersonatedCallbackParam.Method, impersonatedCallbackParam.Param);
				return;
			}
			if (impersonatedCallbackParam.Identity == null || WindowsIdentity.GetCurrent(ifImpersonating: true) != null)
			{
				impersonatedCallbackParam.Method(impersonatedCallbackParam.Param);
				return;
			}
			try
			{
				using (impersonatedCallbackParam.Identity.Impersonate())
				{
					impersonatedCallbackParam.Method(impersonatedCallbackParam.Param);
				}
			}
			catch
			{
				throw;
			}
		}
		finally
		{
			SPRequestManager.ForceDisposal();
		}
	}

	private static void SetContextAndDoWorkItem(object state)
	{
		WrapperState wrapperState = (WrapperState)state;
		OperationContext operationContext = wrapperState.OperationContext;
		SPServiceContext sPServiceContext = wrapperState.SPServiceContext;
		IPrincipal threadPrincipal = wrapperState.ThreadPrincipal;
		WaitCallback waitCallback = wrapperState.WaitCallback;
		object innerState = wrapperState.InnerState;
		OperationContext current = OperationContext.Current;
		OperationContext.Current = operationContext;
		try
		{
			IPrincipal currentPrincipal = Thread.CurrentPrincipal;
			Thread.CurrentPrincipal = threadPrincipal;
			try
			{
				using (new SPServiceContextScope(sPServiceContext))
				{
					waitCallback(innerState);
				}
			}
			finally
			{
				Thread.CurrentPrincipal = currentPrincipal;
			}
		}
		finally
		{
			OperationContext.Current = current;
		}
	}

	private static WrapperState GetServiceRequestWrapperState(WaitCallback callback, object state)
	{
		if (callback == null)
		{
			throw new ArgumentNullException("callback");
		}
		WrapperState wrapperState = new WrapperState();
		wrapperState.InnerState = state;
		wrapperState.WaitCallback = callback;
		wrapperState.OperationContext = OperationContext.Current;
		wrapperState.SPServiceContext = SPServiceContext.Current;
		wrapperState.ThreadPrincipal = Thread.CurrentPrincipal;
		return wrapperState;
	}
}
