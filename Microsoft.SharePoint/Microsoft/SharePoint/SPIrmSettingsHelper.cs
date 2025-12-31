using System;
using System.Security;
using System.Security.AccessControl;
using System.Security.Cryptography.X509Certificates;
using System.Security.Principal;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint;

internal static class SPIrmSettingsHelper
{
	internal const string SubscriptionIrmServerUrlProperty = "IrmServerUrl";

	internal const string ServiceAuthenticationCertificatePersistedName = "IrmServiceAuthCert";

	internal static string ValidateIrmClientStatus(string certificateServer)
	{
		return ValidateIrmClientStatus(irmUseAD: false, certificateServer);
	}

	internal static string ValidateIrmClientStatus(bool irmUseAD, string certificateServer)
	{
		string result = string.Empty;
		string pbstrMachineName = string.Empty;
		int num = -1;
		using (SPRequest sPRequest = SPFarm.Request)
		{
			if (!sPRequest.IrmClientPresent())
			{
				throw new SPException(SPResource.GetString("IrmNoClient"));
			}
			num = sPRequest.IrmClientReady(irmUseAD, certificateServer, out pbstrMachineName);
		}
		switch (num)
		{
		case 1:
			result = SPResource.GetString("IrmUnknownFailure");
			break;
		case 2:
			result = SPResource.GetString("IrmNoServer");
			break;
		case 3:
			result = SPResource.GetString("IrmNoPermissions");
			if (!string.IsNullOrEmpty(pbstrMachineName))
			{
				result = SPResource.GetString("IrmNoPermissionsAsUser", pbstrMachineName);
			}
			break;
		case 4:
			result = SPResource.GetString("IrmNoTrust");
			break;
		case 5:
			result = SPResource.GetString("IrmInvalidDomain");
			break;
		case 6:
			result = SPResource.GetString("IrmWrongClient");
			break;
		default:
			result = SPResource.GetString("IrmUnknownFailure");
			break;
		case 0:
			break;
		}
		return result;
	}

	internal static bool IsSiteSubscriptionIrmEnabled(SPSite site)
	{
		bool result = false;
		SPIrmSettings irmSettings = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings;
		if (irmSettings != null && (irmSettings.IrmRMSEnabled || irmSettings.IrmAddinsEnabled))
		{
			result = true;
			if (irmSettings.IrmSubscriptionScopeSettingsEnabled && site != null && site.SiteSubscription != null)
			{
				SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(site.SiteSubscription);
				if (settings == null)
				{
					result = false;
				}
				else
				{
					string value = null;
					settings.TryGetProperty("IrmServerUrl", out value);
					if (string.IsNullOrEmpty(value))
					{
						result = false;
					}
				}
			}
		}
		return result;
	}

	internal static X509Certificate2 GetServiceCertificateSubjectName(string certificateName)
	{
		X509Certificate2 result = null;
		X509Store x509Store = new X509Store("MY", StoreLocation.LocalMachine);
		try
		{
			x509Store.Open(OpenFlags.ReadOnly);
			X509Certificate2Collection x509Certificate2Collection = x509Store.Certificates.Find(X509FindType.FindBySubjectName, certificateName, validOnly: false);
			if (x509Certificate2Collection == null || x509Certificate2Collection.Count == 0)
			{
				x509Certificate2Collection = x509Store.Certificates.Find(X509FindType.FindBySubjectDistinguishedName, certificateName, validOnly: false);
			}
			if (x509Certificate2Collection != null && x509Certificate2Collection.Count > 0)
			{
				result = x509Certificate2Collection[0];
			}
		}
		finally
		{
			x509Store.Close();
		}
		return result;
	}

	internal static void EnsureServiceAuthenticationCertificateProvisioned(X509Certificate2 certificate, SecureString certificatePassword)
	{
		SPCertificateStore sPCertificateStore = SPCertificateStore.GetMachineCertificateStore("MY", SPFarm.Local);
		if (sPCertificateStore == null)
		{
			ULS.SendTraceTag(1648275u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Medium, "The local My certificate store is null. Attempting to provision it.");
			sPCertificateStore = SPCertificateStore.EnsureMachineCertificateStore("MY", SPFarm.Local);
			sPCertificateStore.Update();
		}
		SPCertificate sPCertificate = SPCertificate.GetCertificateByName("IrmServiceAuthCert", SPFarm.Local);
		if (sPCertificate != null)
		{
			ULS.SendTraceTag(1648273u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Medium, "Found existing IRM Service Authentication Certificate in the Config DB");
			if (string.Compare(sPCertificate.Thumbprint, certificate.Thumbprint, StringComparison.OrdinalIgnoreCase) != 0)
			{
				if (sPCertificateStore.GetCertificateByThumbprint(sPCertificate.Thumbprint) != null)
				{
					sPCertificateStore.RemoveCertificate(sPCertificate);
					sPCertificateStore.Update();
				}
				else
				{
					sPCertificate.Delete();
				}
				sPCertificate = null;
				ULS.SendTraceTag(1648274u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Medium, "Deleted existing IRM Service Authentication Certificate from Config DB");
			}
		}
		try
		{
			CryptoKeySecurity cryptoKeySecurity = new CryptoKeySecurity();
			cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null), CryptoKeyRights.FullControl, AccessControlType.Allow));
			cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null), CryptoKeyRights.FullControl, AccessControlType.Allow));
			cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new NTAccount(SPConstants.WorkerProcessGroupName), CryptoKeyRights.GenericRead | CryptoKeyRights.ReadData, AccessControlType.Allow));
			cryptoKeySecurity.AddAccessRule(new CryptoKeyAccessRule(new SecurityIdentifier(WellKnownSidType.NetworkServiceSid, null), CryptoKeyRights.GenericRead | CryptoKeyRights.ReadData, AccessControlType.Allow));
			if (sPCertificate == null)
			{
				sPCertificate = new SPCertificate("IrmServiceAuthCert", sPCertificateStore, certificate, certificatePassword, cryptoKeySecurity);
			}
			else
			{
				sPCertificate.Import(certificate, certificatePassword, cryptoKeySecurity);
			}
			sPCertificate.Update();
			sPCertificate.Provision();
			sPCertificateStore.Deploy();
			ULS.SendTraceTag(1648276u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.Medium, "Provisioned IRM Service Authentication Certificate");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1648277u, ULSCat.msoulscat_WSS_IRM, ULSTraceLevel.High, "An error occurred when provisioning the IRM Service Authentication Certificate. Error details: {0}", ex.ToString());
			throw;
		}
	}
}
