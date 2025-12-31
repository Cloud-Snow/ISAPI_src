using System;
using System.IdentityModel.Tokens;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Security;
using Microsoft.IdentityModel.Protocols.WSTrust;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public static class SPChannelFactoryOperations
{
	/// <param name="factory"></param>
	/// <param name="authenticationMode"></param>
	/// <typeparam name="TChannel"></typeparam>
	public static void ConfigureCredentials<TChannel>(this ChannelFactory<TChannel> factory, SPServiceAuthenticationMode authenticationMode)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		factory.Credentials.ServiceCertificate.Authentication.CustomCertificateValidator = SPCertificateValidator.Default;
		factory.Credentials.ServiceCertificate.Authentication.CertificateValidationMode = X509CertificateValidationMode.Custom;
		SPCertificateValidator.SetServicePointManagerCertificateValidationPolicy();
		if (authenticationMode == SPServiceAuthenticationMode.Claims)
		{
			factory.ConfigureChannelFactory();
			factory.Credentials.IssuedToken.LocalIssuerAddress = SPSecurityTokenServiceApplication.EndpointAddress;
			factory.Credentials.IssuedToken.LocalIssuerBinding = SPSecurityTokenServiceApplication.Binding;
			SPServiceContextBehavior.Attach(factory);
			return;
		}
		throw new ArgumentOutOfRangeException("authenticationMode");
	}

	/// <returns>Returns <see cref="{0}" />.</returns>
	/// <param name="factory"></param>
	/// <typeparam name="TChannel"></typeparam>
	public static TChannel CreateChannelActingAsLoggedOnUser<TChannel>(this ChannelFactory<TChannel> factory)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		return InternalCreateChannelActingAsLoggedOnUser(factory, null, null);
	}

	/// <returns>Returns <see cref="{0}" />.</returns>
	/// <param name="factory"></param>
	/// <param name="address"></param>
	/// <typeparam name="TChannel"></typeparam>
	public static TChannel CreateChannelActingAsLoggedOnUser<TChannel>(this ChannelFactory<TChannel> factory, EndpointAddress address)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		if (null == address)
		{
			throw new ArgumentNullException("address");
		}
		return InternalCreateChannelActingAsLoggedOnUser(factory, address, null);
	}

	/// <returns>Returns <see cref="{0}" />.</returns>
	/// <param name="factory"></param>
	/// <param name="address"></param>
	/// <param name="via"></param>
	/// <typeparam name="TChannel"></typeparam>
	public static TChannel CreateChannelActingAsLoggedOnUser<TChannel>(this ChannelFactory<TChannel> factory, EndpointAddress address, Uri via)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		if (null == address)
		{
			throw new ArgumentNullException("address");
		}
		return InternalCreateChannelActingAsLoggedOnUser(factory, address, via);
	}

	public static TChannel CreateChannelAsProcess<TChannel>(this ChannelFactory<TChannel> factory)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		return factory.CreateChannelAsProcess(null, null);
	}

	public static TChannel CreateChannelAsProcess<TChannel>(this ChannelFactory<TChannel> factory, EndpointAddress address)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		if (null == address)
		{
			throw new ArgumentNullException("address");
		}
		return factory.CreateChannelAsProcess(address, null);
	}

	public static TChannel CreateChannelAsProcess<TChannel>(this ChannelFactory<TChannel> factory, EndpointAddress address, Uri via)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		if (null == address)
		{
			throw new ArgumentNullException("address");
		}
		using (new SPMonitoredScope("CreateChannelAsProcess:" + typeof(TChannel).FullName))
		{
			if (address.Identity == null)
			{
				address = new EndpointAddress(address.Uri, EndpointIdentity.CreateDnsIdentity(address.Uri.DnsSafeHost), address.Headers);
			}
			SecurityToken processSecurityTokenForServiceContext = SPSecurityContext.GetProcessSecurityTokenForServiceContext();
			using (new SPMonitoredScope("CreateChannelWithIssuedToken"))
			{
				if (null == address)
				{
					return ChannelFactoryOperations.CreateChannelWithIssuedToken(factory, processSecurityTokenForServiceContext);
				}
				return factory.CreateChannelWithIssuedToken(address, via, processSecurityTokenForServiceContext);
			}
		}
	}

	private static TChannel InternalCreateChannelActingAsLoggedOnUser<TChannel>(ChannelFactory<TChannel> factory, EndpointAddress address, Uri via)
	{
		if (factory == null)
		{
			throw new ArgumentNullException("factory");
		}
		if (null == address)
		{
			throw new ArgumentNullException("address");
		}
		Uri contextUri = new Uri("urn:schemas-microsoft-com:sharepoint:service");
		if (address.Identity == null)
		{
			address = new EndpointAddress(address.Uri, EndpointIdentity.CreateDnsIdentity(address.Uri.DnsSafeHost), address.Headers);
		}
		using (new SPMonitoredScope("CreateChannelActingAsLoggedOnUser:" + typeof(TChannel).FullName))
		{
			SecurityToken issuedToken = SPSecurityContext.SecurityTokenForServiceContext(contextUri);
			using (new SPMonitoredScope("CreateChannelWithIssuedToken"))
			{
				if (null == address)
				{
					return ChannelFactoryOperations.CreateChannelWithIssuedToken(factory, issuedToken);
				}
				return factory.CreateChannelWithIssuedToken(address, via, issuedToken);
			}
		}
	}
}
