using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicySync;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Internal;

[Guid("88B23A10-AEA7-45E0-9777-C82FC067D43E")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class TenantInfoProvider : ITenantInfoProvider, IDisposable
{
	private string policyCenterSiteUrl;

	private string tenantInfoKeyName;

	private static Dictionary<Workload, string> workloadMapping = new Dictionary<Workload, string>
	{
		{
			Workload.SharePoint,
			"UnifiedPolicySyncTenantInfo"
		},
		{
			Workload.SharePointOnPremises,
			"UnifiedPolicySyncTenantInfo"
		},
		{
			Workload.OneDriveForBusiness,
			"UnifiedPolicySyncTenantInfoOfOD4B"
		}
	};

	public TenantInfoProvider(string policyCenterSiteUrl, Workload workload)
	{
		if (string.IsNullOrEmpty(policyCenterSiteUrl))
		{
			throw new ArgumentNullException("policyCenterSiteUrl");
		}
		if (!workloadMapping.ContainsKey(workload))
		{
			throw new ArgumentException("Workload " + workload.ToString() + " is not supported!");
		}
		this.policyCenterSiteUrl = policyCenterSiteUrl;
		tenantInfoKeyName = workloadMapping[workload];
	}

	public void Save(TenantInfo tenantInfo)
	{
		try
		{
			using SPSite sPSite = new SPSite(policyCenterSiteUrl);
			SPWeb rootWeb = sPSite.RootWeb;
			rootWeb.Properties[tenantInfoKeyName] = SPComplianceUtility.ObjectToString(tenantInfo);
			rootWeb.Properties.Update();
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(4822547u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: TenantInfo save SiteNotFound Exception {1}: {2}", ex.Message, ex.StackTrace);
			throw new SyncAgentTransientException(ex.Message, ex, isPerObjectException: true);
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(4788959u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: TenantInfo save Exception {1}: {2}", ex2.Message, ex2.StackTrace);
			throw new SyncAgentTransientException(ex2.Message, ex2);
		}
	}

	public TenantInfo Load()
	{
		try
		{
			TenantInfo result = null;
			using (SPSite sPSite = new SPSite(policyCenterSiteUrl))
			{
				SPWeb rootWeb = sPSite.RootWeb;
				if (rootWeb.Properties.ContainsKey(tenantInfoKeyName))
				{
					result = (TenantInfo)SPComplianceUtility.StringToObject(rootWeb.Properties[tenantInfoKeyName]);
				}
			}
			return result;
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(4822548u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: TenantInfo save SiteNotFound Exception {1}: {2}", ex.Message, ex.StackTrace);
			throw new SyncAgentTransientException(ex.Message, ex, isPerObjectException: true);
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(4788960u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedPolicySyncError: TenantInfo load Exception {1}: {2}", ex2.Message, ex2.StackTrace);
			throw new SyncAgentTransientException(ex2.Message, ex2);
		}
	}

	public void Dispose()
	{
	}
}
