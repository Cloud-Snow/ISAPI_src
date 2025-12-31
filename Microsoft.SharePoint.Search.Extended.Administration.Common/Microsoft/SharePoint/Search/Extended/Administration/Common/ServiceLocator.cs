using System;
using System.Collections.Specialized;
using System.Configuration;
using System.ServiceModel;
using System.ServiceModel.Configuration;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal class ServiceLocator<T> : AbstractLocator
{
	private T channel;

	private ServiceLifecycleAware listener;

	private bool IsFaulted { get; set; }

	public T Service
	{
		get
		{
			lock (this)
			{
				if (channel == null || IsFaulted)
				{
					channel = CreateChannel();
				}
				return channel;
			}
		}
	}

	public ServiceLocator(ServiceLifecycleAware listener)
		: base(null, null)
	{
		this.listener = listener;
	}

	public ServiceLocator(string endpointName)
		: this(new AdminConfiguration().Configuration, endpointName)
	{
	}

	public ServiceLocator(string configFile, string endPointName)
		: this(new AdminConfiguration(configFile).Configuration, endPointName)
	{
	}

	public ServiceLocator(Configuration configuration, string endPointName)
		: base(configuration, endPointName)
	{
	}

	private T CreateChannel()
	{
		ConfigurationChannelFactory<T> configurationChannelFactory = new ConfigurationChannelFactory<T>(base.EndPointName, base.Configuration, null);
		T val = configurationChannelFactory.CreateChannel();
		IsFaulted = false;
		IContextChannel contextChannel = (IContextChannel)(object)val;
		contextChannel.Faulted += OnChannelFaulted;
		contextChannel.OperationTimeout = new TimeSpan(0, 0, GetOperationTimeoutValue());
		return val;
	}

	public override void Dispose()
	{
		GC.SuppressFinalize(this);
		DisposeChannel(channel);
	}

	private void DisposeChannel(T oldChannel)
	{
		if (oldChannel != null)
		{
			SafeClose((ICommunicationObject)(object)oldChannel);
		}
	}

	private void OnChannelFaulted(object sender, EventArgs e)
	{
		IsFaulted = true;
		ICommunicationObject communicationObject = (ICommunicationObject)sender;
		SafeClose(communicationObject);
		lock (this)
		{
			communicationObject.Faulted -= OnChannelFaulted;
			channel = default(T);
		}
	}

	private static void SafeClose(ICommunicationObject communicationObject)
	{
		if (communicationObject == null)
		{
			return;
		}
		try
		{
			if (communicationObject.State != CommunicationState.Faulted)
			{
				communicationObject.Close();
			}
			else
			{
				communicationObject.Abort();
			}
		}
		catch (CommunicationException)
		{
			communicationObject.Abort();
		}
		catch (TimeoutException)
		{
			communicationObject.Abort();
		}
		catch (Exception)
		{
			communicationObject.Abort();
			throw;
		}
	}

	private static EndpointAddress CreateEndpointAddress(Uri uri, IdentityElement identityElement)
	{
		if (identityElement == null)
		{
			return new EndpointAddress(uri.AbsoluteUri);
		}
		if (identityElement.UserPrincipalName != null && !string.IsNullOrEmpty(identityElement.UserPrincipalName.Value))
		{
			EndpointIdentity identity = EndpointIdentity.CreateUpnIdentity(identityElement.UserPrincipalName.Value);
			return new EndpointAddress(uri, identity);
		}
		if (identityElement.ServicePrincipalName != null && !string.IsNullOrEmpty(identityElement.ServicePrincipalName.Value))
		{
			EndpointIdentity identity2 = EndpointIdentity.CreateSpnIdentity(identityElement.ServicePrincipalName.Value);
			return new EndpointAddress(uri, identity2);
		}
		return new EndpointAddress(uri.AbsoluteUri);
	}

	private int GetOperationTimeoutValue()
	{
		int result = 10800;
		if (base.Configuration != null)
		{
			KeyValueConfigurationElement keyValueConfigurationElement = base.Configuration.AppSettings.Settings["WCFOperationTimeOutInSeconds"];
			if (keyValueConfigurationElement != null && keyValueConfigurationElement.Value != null)
			{
				int.TryParse(keyValueConfigurationElement.Value, out result);
			}
		}
		else
		{
			string configurationValue = GetConfigurationValue(ConfigurationManager.AppSettings, "WCFOperationTimeOutInSeconds");
			if (configurationValue != null)
			{
				int.TryParse(configurationValue, out result);
			}
		}
		return result;
	}

	private string GetConfigurationValue(NameValueCollection c, string key)
	{
		foreach (string key2 in c.Keys)
		{
			if (key.Equals(key2))
			{
				return c[key];
			}
		}
		return null;
	}
}
