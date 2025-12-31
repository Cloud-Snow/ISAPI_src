using System;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.ServiceModel.Description;
using System.ServiceModel.Dispatcher;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal sealed class SPSecurityTokenServiceBehavior : IEndpointBehavior, IClientMessageInspector, ICallContextInitializer
{
	private sealed class SPSecurityTokenServiceCorrelationState : IDisposable
	{
		private SPMonitoredScope m_MonitoredScope;

		private bool m_EndUlsCorrelation;

		internal SPSecurityTokenServiceCorrelationState(SPMonitoredScope monitoredScope)
			: this(monitoredScope, endUlsCorrelation: false)
		{
		}

		internal SPSecurityTokenServiceCorrelationState(SPMonitoredScope monitoredScope, bool endUlsCorrelation)
		{
			if (monitoredScope != null)
			{
				m_MonitoredScope = monitoredScope;
			}
			m_EndUlsCorrelation = endUlsCorrelation;
		}

		public void Dispose()
		{
			if (m_MonitoredScope != null)
			{
				m_MonitoredScope.Dispose();
				SPServiceCallCounter.IncrementValue(m_MonitoredScope);
				m_MonitoredScope = null;
			}
			if (m_EndUlsCorrelation)
			{
				ULS.CorrelationEnd();
			}
		}
	}

	private const uint MonitoredScopeExecutionTimeThresholdInMsecs = 100u;

	private static readonly SPSecurityTokenServiceBehavior s_Singleton = new SPSecurityTokenServiceBehavior();

	private SPSecurityTokenServiceBehavior()
	{
	}

	internal static void Attach(ChannelFactory channelFactory)
	{
		channelFactory?.Endpoint.Behaviors.Add(s_Singleton);
	}

	internal static void Attach(ServiceHostBase serviceHost)
	{
		if (serviceHost == null)
		{
			return;
		}
		foreach (ServiceEndpoint endpoint in serviceHost.Description.Endpoints)
		{
			endpoint.Behaviors.Add(s_Singleton);
		}
	}

	object ICallContextInitializer.BeforeInvoke(InstanceContext instanceContext, IClientChannel channel, Message message)
	{
		SPRequestUsageMonitoredScope sPRequestUsageMonitoredScope = null;
		bool endUlsCorrelation = false;
		using (new SPMonitoredScope(true, "InitializeSecurityTokenServiceOperationServer", 100u))
		{
			if (message != null && message.Headers != null)
			{
				int num = message.Headers.FindHeader("SecurityTokenService", "http://schemas.microsoft.com/sharepoint/securitytokenservice");
				if (num >= 0)
				{
					SPSecurityTokenServiceHeaderInfo header = message.Headers.GetHeader<SPSecurityTokenServiceHeaderInfo>(num);
					if (header != null)
					{
						ULS.CorrelationStart(header.CorrelationId);
						endUlsCorrelation = true;
					}
				}
				else
				{
					ULS.SendTraceTag(1050082u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Getting SecurityTokenService Headers failed, no correlation ID flow.");
				}
				if (channel != null)
				{
					ULS.SendTraceTag(1050083u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "SecurityTokenServiceReceiveRequest: LocalAddress: '{0}' Channel: '{1}' Action: '{2}' MessageId: '{3}'", channel.LocalAddress, channel.GetType().FullName, message.Headers.Action, message.Headers.MessageId);
				}
			}
		}
		sPRequestUsageMonitoredScope = new SPRequestUsageMonitoredScope(clearCorrelationId: false, "ExecuteSecurityTokenServiceOperationServer");
		return new SPSecurityTokenServiceCorrelationState(sPRequestUsageMonitoredScope, endUlsCorrelation);
	}

	void ICallContextInitializer.AfterInvoke(object correlationState)
	{
		if (correlationState == null)
		{
			return;
		}
		using (new SPMonitoredScope("CleanUpSecurityTokenServiceOperation", 100u))
		{
			if (correlationState is SPSecurityTokenServiceCorrelationState sPSecurityTokenServiceCorrelationState)
			{
				sPSecurityTokenServiceCorrelationState.Dispose();
			}
			else
			{
				ULS.SendTraceTag(1050112u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.High, "Not a valid SecurityTokenServiceCorrelationState, Dispose failed in AfterInvoke.");
			}
		}
	}

	void IEndpointBehavior.ApplyClientBehavior(ServiceEndpoint endpoint, ClientRuntime clientRuntime)
	{
		clientRuntime?.MessageInspectors.Add(this);
	}

	void IEndpointBehavior.ApplyDispatchBehavior(ServiceEndpoint endpoint, EndpointDispatcher endpointDispatcher)
	{
		if (endpointDispatcher == null)
		{
			return;
		}
		foreach (DispatchOperation operation in endpointDispatcher.DispatchRuntime.Operations)
		{
			operation.CallContextInitializers.Add(this);
		}
	}

	void IEndpointBehavior.AddBindingParameters(ServiceEndpoint endpoint, BindingParameterCollection bindingParameters)
	{
	}

	void IEndpointBehavior.Validate(ServiceEndpoint endpoint)
	{
	}

	object IClientMessageInspector.BeforeSendRequest(ref Message request, IClientChannel channel)
	{
		if (request != null && request.Headers != null && channel != null)
		{
			ULS.SendTraceTag(1050113u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "SecurityTokenServiceSendRequest: RemoteAddress: '{0}' Channel: '{1}' Action: '{2}' MessageId: '{3}'", channel.RemoteAddress, channel.GetType().FullName, request.Headers.Action, request.Headers.MessageId);
			using (new SPMonitoredScope("InitializeSecurityTokenServiceOperationCaller", 100u))
			{
				SPSecurityTokenServiceHeaderInfo sPSecurityTokenServiceHeaderInfo = SPSecurityTokenServiceHeaderInfo.Create();
				if (sPSecurityTokenServiceHeaderInfo != null)
				{
					MessageHeader header = MessageHeader.CreateHeader("SecurityTokenService", "http://schemas.microsoft.com/sharepoint/securitytokenservice", sPSecurityTokenServiceHeaderInfo);
					request.Headers.Add(header);
					ULS.SendTraceTag(1050114u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "The SecurityTokenServiceHeaderInfo including the correlation ID was added.");
				}
			}
		}
		SPMonitoredScope monitoredScope = new SPMonitoredScope("ExecuteSecurityTokenServiceOperationCaller:" + ((request.Headers == null) ? "" : request.Headers.Action));
		return new SPSecurityTokenServiceCorrelationState(monitoredScope);
	}

	void IClientMessageInspector.AfterReceiveReply(ref Message reply, object correlationState)
	{
		if (correlationState == null)
		{
			return;
		}
		using (new SPMonitoredScope("CleanUpSecurityTokenServiceOperation", 100u))
		{
			if (correlationState is SPSecurityTokenServiceCorrelationState sPSecurityTokenServiceCorrelationState)
			{
				sPSecurityTokenServiceCorrelationState.Dispose();
			}
			else
			{
				ULS.SendTraceTag(1050115u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Not a valid SecurityTokenServiceCorrelationState, Dispose failed in AfterReceiveReply.");
			}
		}
	}
}
