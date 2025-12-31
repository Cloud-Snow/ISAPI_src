using System;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicySync;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class TenantInfoProviderFactory : ITenantInfoProviderFactory
{
	public ITenantInfoProvider CreateTenantInfoProvider(TenantContext tenantContext, Workload workload)
	{
		if (tenantContext == null)
		{
			throw new ArgumentNullException("tenantContext");
		}
		if (string.IsNullOrEmpty(tenantContext.TenantContextInfo))
		{
			throw new ArgumentNullException("TenantContextInfo");
		}
		return new TenantInfoProvider(tenantContext.TenantContextInfo, workload);
	}
}
