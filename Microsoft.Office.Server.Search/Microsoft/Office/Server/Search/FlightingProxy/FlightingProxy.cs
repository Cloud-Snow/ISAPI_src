using System;
using System.Runtime.InteropServices;
using Microsoft.Ceres.Flighting;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.FlightingProxy;

[ClassInterface(ClassInterfaceType.None)]
[ComVisible(true)]
[Guid("0FF1CE16-0046-0000-0000-000000000000")]
[ProgId("OSearch16.FlightingProxy")]
internal class FlightingProxy : MarshalByRefObject, IFlightingProxy
{
	public ulong IsAzurePluginEnabled(Guid tenantID, out bool isEnabled)
	{
		ulong result = 0uL;
		isEnabled = false;
		try
		{
			string userId = tenantID.ToString();
			if (VariantConfiguration.IsFeatureEnabled(ExpFeatureId.AzurePlugin, userId))
			{
				isEnabled = true;
				return result;
			}
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6296342u, ULSCat.msoulscat_SEARCH_AzurePI, ULSTraceLevel.High, "FlightingProxy::IsAzurePluginEnabled: exception thrown, message {0}", ex.Message);
			return (ulong)ex.HResult;
		}
	}

	public ulong IsPeopleDeletesFromWebServiceEnabled(Guid tenantID, out bool isEnabled)
	{
		ulong result = 0uL;
		isEnabled = false;
		try
		{
			string text = tenantID.ToString("D");
			if (VariantConfiguration.IsFeatureEnabled(ExpFeatureId.PeopleDeletesFromWebService, text))
			{
				isEnabled = true;
				ULS.SendTraceTag(6571106u, ULSCat.msoulscat_SEARCH_PHMatrix, ULSTraceLevel.High, "*** D IsEnabled = {0} for strTenantID = {1} ", isEnabled.ToString(), text);
				return result;
			}
			text = tenantID.ToString("B");
			if (VariantConfiguration.IsFeatureEnabled(ExpFeatureId.PeopleDeletesFromWebService, text))
			{
				isEnabled = true;
				ULS.SendTraceTag(6571107u, ULSCat.msoulscat_SEARCH_PHMatrix, ULSTraceLevel.High, "*** B IsEnabled = {0} for strTenantID = {1} ", isEnabled.ToString(), text);
				return result;
			}
			text = tenantID.ToString();
			if (VariantConfiguration.IsFeatureEnabled(ExpFeatureId.PeopleDeletesFromWebService, text))
			{
				isEnabled = true;
				ULS.SendTraceTag(6571136u, ULSCat.msoulscat_SEARCH_PHMatrix, ULSTraceLevel.High, "*** Plain IsEnabled = {0} for strTenantID = {1} ", isEnabled.ToString(), text);
				return result;
			}
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6571137u, ULSCat.msoulscat_SEARCH_PHMatrix, ULSTraceLevel.High, "FlightingProxy::IsPeopleDeletesFromWebServiceEnabled: exception thrown, message {0}", ex.Message);
			return (ulong)ex.HResult;
		}
	}

	public ulong IsSpAclHeaderEnabled(Guid tenantID, out bool isEnabled)
	{
		ulong result = 0uL;
		isEnabled = true;
		ULS.SendTraceTag(8214599u, ULSCat.msoulscat_SEARCH_PHSts, ULSTraceLevel.Verbose, "FlightingProxy::IsSpAclHeaderEnabled: enabled by default for tenant {0}", tenantID);
		return result;
	}
}
