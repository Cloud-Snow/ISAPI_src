using System;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.ContentProcessing.Util;

namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

internal class SpoTenantIdMapper : ITenantIdMapper
{
	private INodeLocal nodeLocal;

	public SpoTenantIdMapper(INodeLocal nodeLocal)
	{
		this.nodeLocal = nodeLocal;
	}

	public string Convert(Guid tenantId)
	{
		string text = string.Empty;
		try
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.VerboseEx))
			{
				ULS.SendTraceTag(6853397u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, "TenantIDToADOUConverter: Asking for tenant {0}.", tenantId);
			}
			SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetSearchServiceApplication(nodeLocal);
			PushTenantInformation pushTenantInfo = searchServiceApplication.GetPushTenantInfo(tenantId);
			if (pushTenantInfo == null)
			{
				throw new EvaluationException($"ACL mapper: no tenant information available for tenant {tenantId}");
			}
			text = pushTenantInfo.AdOU;
			if (string.IsNullOrEmpty(text))
			{
				throw new EvaluationException($"ACL mapper: AD directory context for tenant {tenantId} is not set");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6853398u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Unexpected, "Unable to extract TenantID<->ADOU conversion. Exception: {0}", ex);
		}
		return text;
	}
}
