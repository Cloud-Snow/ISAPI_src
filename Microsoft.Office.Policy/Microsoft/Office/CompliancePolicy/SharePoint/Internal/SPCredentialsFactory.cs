using System;
using System.Net;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.PolicySync;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.IdentityModel.OAuth2;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCredentialsFactory : ICredentialsFactory
{
	public ICredentials GetCredential(TenantContext tenantContext)
	{
		ICredentials result = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			string tenantContextInfo = tenantContext.TenantContextInfo;
			using SPSite sPSite = new SPSite(tenantContextInfo, SPUserToken.SystemAccount);
			Guid? msoTenantId = SPComplianceUtility.GetMsoTenantId(sPSite);
			if (msoTenantId.HasValue)
			{
				SPServiceContext context = SPServiceContext.GetContext(sPSite);
				using (new SPServiceContextScope(context))
				{
					result = SPOAuth2BearerCredentials.Create(null, msoTenantId.Value.ToString());
					return;
				}
			}
			string resourceString = Utility.GetResourceString(PolicyResourceManager.Ids.IPUnifiedPolicySync_MsoTenantIdNotFound, sPSite.Url);
			ULS.SendTraceTag(5830495u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: " + resourceString);
			throw new SyncAgentPermanentException(resourceString);
		});
		return result;
	}

	public ICredentials GetCredential(Guid tenantId)
	{
		throw new NotImplementedException();
	}

	public X509Certificate2 GetCredential(string certificateSubject)
	{
		if (string.IsNullOrEmpty(certificateSubject))
		{
			throw new ArgumentException("certificateSubject");
		}
		X509Certificate2Collection x509Certificate2Collection = null;
		X509Store x509Store = null;
		X509Certificate2 x509Certificate = null;
		try
		{
			x509Store = new X509Store(StoreName.My, StoreLocation.LocalMachine);
			x509Store.Open(OpenFlags.OpenExistingOnly);
			x509Certificate2Collection = x509Store.Certificates.Find(X509FindType.FindBySubjectDistinguishedName, certificateSubject, validOnly: false);
			if (x509Certificate2Collection == null || x509Certificate2Collection.Count == 0)
			{
				throw new ArgumentException("The cert " + certificateSubject + " is not found", "certificateSubject");
			}
			return x509Certificate2Collection[0];
		}
		catch (CryptographicException ex)
		{
			throw new SyncAgentTransientException(ex.Message, ex);
		}
		finally
		{
			x509Store?.Close();
		}
	}
}
