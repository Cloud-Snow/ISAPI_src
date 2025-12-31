using System;
using System.IdentityModel.Selectors;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Security;
using Microsoft.IdentityModel.Configuration;
using Microsoft.IdentityModel.Tokens;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.IdentityModel;

namespace Microsoft.SharePoint;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public static class SPServiceHostOperations
{
	public static void Configure(this ServiceHostBase serviceHost, SPServiceAuthenticationMode authenticationMode)
	{
		if (serviceHost == null)
		{
			throw new ArgumentNullException("serviceHost");
		}
		SPServiceApplication current = SPServiceApplication.Current;
		SPIisWebServiceApplication sPIisWebServiceApplication = current as SPIisWebServiceApplication;
		if (authenticationMode == SPServiceAuthenticationMode.Claims)
		{
			Microsoft.IdentityModel.Configuration.ServiceConfiguration serviceConfiguration = new Microsoft.IdentityModel.Configuration.ServiceConfiguration();
			serviceConfiguration.SaveBootstrapTokens = true;
			serviceConfiguration.IssuerNameRegistry = SPIssuerNameRegistry.ServiceIssuerNameRegistry;
			SPSaml11BaseTokenHandler sPSaml11BaseTokenHandler = new SPSaml11BaseTokenHandler();
			serviceConfiguration.SecurityTokenHandlers.AddOrReplace(sPSaml11BaseTokenHandler);
			AudienceRestriction audienceRestriction = serviceConfiguration.SecurityTokenHandlers.Configuration.AudienceRestriction;
			audienceRestriction.AudienceMode = AudienceUriMode.Always;
			audienceRestriction.AllowedAudienceUris.Clear();
			audienceRestriction.AllowedAudienceUris.Add(new Uri("urn:schemas-microsoft-com:sharepoint:service"));
			if (null != sPIisWebServiceApplication)
			{
				serviceHost.Credentials.ServiceCertificate.Certificate = sPIisWebServiceApplication.ServiceCertificate;
				serviceHost.Authorization.ServiceAuthorizationManager = new SPIisWebServiceAuthorizationManager(authenticationMode);
			}
			serviceConfiguration.CertificateValidator = SPServiceHostCertificateValidator.Default;
			serviceConfiguration.CertificateValidationMode = X509CertificateValidationMode.Custom;
			FederatedServiceCredentials.ConfigureServiceHost(serviceHost, serviceConfiguration);
			if (null != sPIisWebServiceApplication)
			{
				SPServiceContextBehavior.Attach(serviceHost);
			}
			return;
		}
		throw new ArgumentOutOfRangeException("authenticationMode");
	}
}
