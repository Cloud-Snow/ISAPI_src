using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[DataContract(Name = "ExternalRequest", Namespace = "http://schemas.microsoft.com/sharepoint/externalrequest")]
public class SPExternalRequestHeaderInfo : ServiceCallHeaderInfo
{
	public const string HeaderName = "ExternalRequest";

	public const string HeaderNamespace = "http://schemas.microsoft.com/sharepoint/externalrequest";

	[DataMember(Name = "correlationId")]
	private Guid m_CorrelationId;

	[DataMember(Name = "devdashboardIsEnabled")]
	private bool m_DeveloperDashboardIsEnabled;

	[DataMember(Name = "ulstraceOverrideLevel")]
	private int m_ULSTraceOverrideLevel;

	[DataMember(Name = "scopeId")]
	private long m_ScopeId;

	internal override Guid CorrelationId => m_CorrelationId;

	internal override int ULSTraceOverrideLevel => m_ULSTraceOverrideLevel;

	internal override bool DeveloperDashboardIsEnabled => m_DeveloperDashboardIsEnabled;

	internal override long ScopeId => m_ScopeId;

	private SPExternalRequestHeaderInfo(Guid correlationId, bool developerDashboardIsEnabled, int ulsTraceOverrideLevel, long scopeId)
	{
		m_CorrelationId = correlationId;
		m_DeveloperDashboardIsEnabled = developerDashboardIsEnabled;
		m_ULSTraceOverrideLevel = ulsTraceOverrideLevel;
		m_ScopeId = scopeId;
	}

	public static SPExternalRequestHeaderInfo Create()
	{
		ULSTraceLevel level = ULSTraceLevel.Unexpected;
		if (!ULS.GetOverrideTraceLevel(ref level))
		{
			level = ULSTraceLevel.Unexpected;
		}
		SPMonitoredScope current = SPMonitoredScope.Current;
		return new SPExternalRequestHeaderInfo(ULS.CorrelationGetVisibleID(), current.IsDeveloperDashboardEnabled, (int)level, current.ScopeId);
	}
}
