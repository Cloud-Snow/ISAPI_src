using System;
using System.Collections.Generic;
using System.Configuration;
using System.Diagnostics;
using System.Globalization;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.ServiceModel.Configuration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Infrastructure;

internal class ChannelInvoke<TChannel> : IDisposable where TChannel : class
{
	private object syncRoot = new object();

	private bool hasBeenDisposed;

	private Dictionary<string, ChannelFactory<TChannel>> channelFactories;

	internal Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings Settings { get; private set; }

	internal ChannelInvoke(Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings channelInvokeSettings)
	{
		if (channelInvokeSettings == null)
		{
			throw new ArgumentNullException("channelInvokeSettings");
		}
		Settings = channelInvokeSettings;
	}

	public void Dispose()
	{
		if (hasBeenDisposed)
		{
			return;
		}
		using (new SPLoggingLockTag(6420190u, syncRoot))
		{
			if (hasBeenDisposed || channelFactories == null)
			{
				return;
			}
			foreach (ChannelFactory<TChannel> value in channelFactories.Values)
			{
				CloseOrAbortCommunicationObject(value);
			}
			channelFactories = null;
			hasBeenDisposed = true;
		}
	}

	internal void ExecuteOnChannel(string operationName, Action<TChannel> codeBlock)
	{
		ExecuteOnChannel(operationName, codeBlock, Settings);
	}

	internal void ExecuteOnChannel(string operationName, Action<TChannel> codeBlock, Microsoft.Office.Server.Infrastructure.ChannelInvokeSettings channelInvokeSettings)
	{
		ValidateNotDisposed();
		if (string.IsNullOrWhiteSpace(operationName))
		{
			throw new ArgumentNullException("operationName");
		}
		if (codeBlock == null)
		{
			throw new ArgumentNullException("codeBlock");
		}
		if (channelInvokeSettings == null)
		{
			throw new ArgumentNullException("channelInvokeSettings");
		}
		if (channelInvokeSettings.ClientConfiguration == null)
		{
			throw new ArgumentNullException("channelInvokeSettings", typeof(Configuration).ToString());
		}
		if (channelInvokeSettings.ServiceLoadBalancer == null)
		{
			throw new ArgumentNullException("channelInvokeSettings", typeof(SPServiceLoadBalancer).ToString());
		}
		SPServiceLoadBalancerContext sPServiceLoadBalancerContext = null;
		TChannel val = null;
		bool flag = false;
		HashSet<Uri> hashSet = new HashSet<Uri>();
		Uri uri = null;
		int num = 0;
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		checked
		{
			do
			{
				try
				{
					using (new SPMonitoredScope("ChannelInvoke::" + operationName))
					{
						sPServiceLoadBalancerContext = channelInvokeSettings.ServiceLoadBalancer.BeginOperation();
						uri = sPServiceLoadBalancerContext.EndpointAddress;
						if (uri == null)
						{
							ULS.SendTraceTag(4498203u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ChannelInvoke::{0}::{1} -- Load balancer context returned a NULL endpoint address.", operationName, num);
							throw new InvalidOperationException(StringResourceManager.GetString("InvalidUrlErrorText"));
						}
						uri = channelInvokeSettings.EndpointAddressModifier(uri);
						if (hashSet.Contains(uri))
						{
							num = 3;
							ULS.SendTraceTag(4498204u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ChannelInvoke::{0}::{1} -- Load balancer returned a PREVIOUS endpoint [{2}]. Getting channel for one last retry.", operationName, num, uri);
						}
						else
						{
							num = 1;
							ULS.SendTraceTag(4498205u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ChannelInvoke::{0}::{1} -- Getting channel from NEW endpoint [{2}].", operationName, num, uri);
						}
						val = GetChannel(uri, channelInvokeSettings.ClientConfiguration, channelInvokeSettings.RequireDelegation);
						ULS.SendTraceTag(4498206u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ChannelInvoke::{0}::{1} -- Executing code block on endpoint [{2}].", operationName, num, uri);
						long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
						codeBlock(val);
						flag = false;
						stopwatch.Stop();
						long num2 = stopwatch.ElapsedMilliseconds - elapsedMilliseconds;
						ULS.SendTraceTag(4498207u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ChannelInvoke::{0}::{1} -- Code block executed on endpoint [{2}]. CurrentElapsedTime(ms): {3} TotalElapsedTime(ms): {4}", operationName, num, uri, num2, stopwatch.ElapsedMilliseconds);
					}
				}
				catch (TimeoutException ex)
				{
					ULS.SendTraceTag(4498208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ChannelInvoke::{0}::{1} -- TimeoutException occurred: {2}", operationName, num, ex.ToString());
					if (sPServiceLoadBalancerContext != null)
					{
						sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
					}
					flag = true;
					if (num >= 2)
					{
						throw;
					}
				}
				catch (FaultException ex2)
				{
					ULS.SendTraceTag(4498209u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ChannelInvoke::{0}::{1} -- FaultException occurred: {2}", operationName, num, FaultExceptionLogMessage(ex2));
					bool flag2 = false;
					if (ex2.Code != null && ex2.Code.SubCode != null && string.Equals(ex2.Code.Name, "Receiver", StringComparison.OrdinalIgnoreCase) && string.Equals(ex2.Code.SubCode.Name, "InternalServiceFault", StringComparison.OrdinalIgnoreCase))
					{
						flag = true;
						flag2 = true;
					}
					if (flag2 && sPServiceLoadBalancerContext != null)
					{
						sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
					}
					if (!flag || num >= 2)
					{
						throw;
					}
				}
				catch (CommunicationException ex3)
				{
					ULS.SendTraceTag(4498210u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ChannelInvoke::{0}::{1} -- CommunicationException occurred: {2}", operationName, num, ex3.ToString());
					if (sPServiceLoadBalancerContext != null)
					{
						sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
					}
					flag = ex3 is ChannelTerminatedException || ex3 is EndpointNotFoundException || ex3 is ServerTooBusyException;
					if (!flag || num >= 2)
					{
						throw;
					}
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(4498211u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "ChannelInvoke::{0}::{1} -- Exception occurred: {2}", operationName, num, ex4.ToString());
					if (sPServiceLoadBalancerContext != null)
					{
						sPServiceLoadBalancerContext.Status = SPServiceLoadBalancerStatus.Failed;
					}
					throw;
				}
				finally
				{
					num++;
					CloseOrAbortCommunicationObject(val as IChannel);
					hashSet.Add(uri);
					sPServiceLoadBalancerContext?.EndOperation();
				}
			}
			while (flag && num <= 2);
		}
	}

	private TChannel GetChannel(Uri address, Configuration clientConfiguration, bool requireDelegation)
	{
		if (address == null)
		{
			throw new ArgumentNullException("address");
		}
		if (clientConfiguration == null)
		{
			throw new ArgumentNullException("clientConfiguration");
		}
		TChannel val = null;
		string endpointConfigurationName = GetEndpointConfigurationName(address);
		ChannelFactory<TChannel> channelFactory = GetChannelFactory(endpointConfigurationName, clientConfiguration);
		EndpointAddress address2 = new EndpointAddress(address);
		try
		{
			if (requireDelegation)
			{
				ULS.SendTraceTag(4498240u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ChannelInvoke::GetChannel -- Creating channel for current user on endpoint [{0}].", address);
				val = channelFactory.CreateChannelActingAsLoggedOnUser(address2);
			}
			else
			{
				ULS.SendTraceTag(4498241u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ChannelInvoke::GetChannel -- Creating channel for current process on endpoint [{0}].", address);
				val = channelFactory.CreateChannelAsProcess(address2);
			}
			ULS.SendTraceTag(4498242u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ChannelInvoke::GetChannel -- Created channel on endpoint [{0}].", address);
			return val;
		}
		catch
		{
			using (new SPLoggingLockTag(6420191u, syncRoot))
			{
				channelFactories.Remove(endpointConfigurationName);
			}
			throw;
		}
	}

	private ChannelFactory<TChannel> GetChannelFactory(string configurationName, Configuration clientConfiguration)
	{
		if (string.IsNullOrEmpty(configurationName))
		{
			throw new ArgumentNullException("configurationName");
		}
		if (clientConfiguration == null)
		{
			throw new ArgumentNullException("clientConfiguration");
		}
		if (channelFactories == null)
		{
			using (new SPLoggingLockTag(6420192u, syncRoot))
			{
				if (channelFactories == null)
				{
					channelFactories = new Dictionary<string, ChannelFactory<TChannel>>();
				}
			}
		}
		ChannelFactory<TChannel> value = null;
		if (!channelFactories.TryGetValue(configurationName, out value))
		{
			using (new SPLoggingLockTag(6420193u, syncRoot))
			{
				if (!channelFactories.TryGetValue(configurationName, out value))
				{
					using (new SPMonitoredScope("ChannelInvoke::GetChannelFactory -- Creating channel factory for client configuration named:" + configurationName))
					{
						value = new ConfigurationChannelFactory<TChannel>(configurationName, clientConfiguration, null);
						value.ConfigureCredentials(SPServiceAuthenticationMode.Claims);
					}
					channelFactories.Add(configurationName, value);
				}
			}
		}
		return value;
	}

	private static string GetEndpointConfigurationName(Uri address)
	{
		if (address == null)
		{
			throw new ArgumentNullException("address");
		}
		string text = null;
		if (address.Scheme == Uri.UriSchemeHttp)
		{
			return "http";
		}
		if (address.Scheme == Uri.UriSchemeHttps)
		{
			return "https";
		}
		throw new ArgumentOutOfRangeException("address", address.Scheme, null);
	}

	private static void CloseOrAbortCommunicationObject(ICommunicationObject communicationObject)
	{
		if (communicationObject == null)
		{
			return;
		}
		try
		{
			if (communicationObject.State != CommunicationState.Closed)
			{
				if (communicationObject.State == CommunicationState.Opened)
				{
					communicationObject.Close();
				}
				else
				{
					communicationObject.Abort();
				}
			}
		}
		catch (TimeoutException)
		{
			communicationObject.Abort();
		}
		catch (CommunicationException)
		{
			communicationObject.Abort();
		}
		catch (ObjectDisposedException)
		{
		}
	}

	private static string FaultExceptionLogMessage(FaultException fex)
	{
		if (fex == null)
		{
			return string.Empty;
		}
		return string.Format(CultureInfo.InvariantCulture, "[FaultCode={0}][FaultSubCode={1}] {2}", new object[3]
		{
			(fex.Code != null) ? fex.Code.Name : "UnspecifiedCode",
			(fex.Code != null && fex.Code.SubCode != null) ? fex.Code.SubCode.Name : "UnspecifiedSubCode",
			fex.ToString()
		});
	}

	private void ValidateNotDisposed()
	{
		if (!hasBeenDisposed)
		{
			return;
		}
		using (new SPLoggingLockTag(6420194u, syncRoot))
		{
			if (hasBeenDisposed)
			{
				throw new ObjectDisposedException(typeof(Microsoft.Office.Server.Infrastructure.ChannelInvoke<TChannel>).ToString());
			}
		}
	}
}
