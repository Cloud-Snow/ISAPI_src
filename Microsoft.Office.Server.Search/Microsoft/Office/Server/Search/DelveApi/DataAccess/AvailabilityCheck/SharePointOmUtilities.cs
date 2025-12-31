using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.Win32;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;

internal sealed class SharePointOmUtilities : Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck.IServiceFabricUtilities
{
	private static readonly Dictionary<string, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment> ServiceEnvDictionary = new Dictionary<string, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment>
	{
		{
			"prod",
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Prod
		},
		{
			"prodbubble",
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Msit
		},
		{
			"msit",
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Msit
		},
		{
			"edog",
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Edog
		},
		{
			"gallatin",
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Gallatin
		},
		{
			"o365test",
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.O365Test
		},
		{
			"testint",
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.TestInt
		}
	};

	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment CurrentEnvironment => GetEnvironment();

	public Guid CurrentTenantId => GetTenantId();

	public string UserPrincipalName => GetUserPrincipalName();

	public string AuthenticationRealm => ExchangeUtility.GetRealm(SPServiceContext.Current);

	public string GetAadGraphEndpoint()
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment serviceEnvironment;
		string output;
		try
		{
			serviceEnvironment = CurrentEnvironment;
		}
		catch (Exception ex)
		{
			output = string.Format(CultureInfo.InvariantCulture, "AadGraphQueryExecutor.GetGraphEndpoint: Getting environment Failed. Defaulting to Prod endpoint. Exception: msg=[{0}] stackTrace=[{1}]", new object[2] { ex.Message, ex.StackTrace });
			ULS.SendTraceTag(8714384u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, output);
			serviceEnvironment = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Prod;
		}
		string text;
		switch (serviceEnvironment)
		{
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Prod:
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Msit:
			text = "graph.windows.net";
			break;
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Gallatin:
			text = "graph.chinacloudapi.cn";
			break;
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.Edog:
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.O365Test:
			text = "graph.ppe.windows.net";
			break;
		case Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment.TestInt:
			text = "graph.msol-test.com";
			break;
		default:
			text = string.Empty;
			break;
		}
		output = string.Format(CultureInfo.InvariantCulture, "AadGraphQueryExecutor.GetGraphEndpoint: Success. EndpointURL - {0}", new object[1] { text });
		ULS.SendTraceTag(8714385u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, output);
		return text;
	}

	private static string GetUserPrincipalName()
	{
		if (!(Thread.CurrentPrincipal.Identity is IClaimsIdentity { IsAuthenticated: not false } claimsIdentity))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledInternalError, "Unable to get UPN. Current user unauthorized.");
		}
		Claim claim = claimsIdentity.Claims.FirstOrDefault((Claim p) => SPClaimTypes.Equals(SPClaimTypes.UserPrincipalName, p.ClaimType));
		if (claim == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledInternalError, "User principal Name claim cannot be found");
		}
		return claim.Value;
	}

	private static Guid GetTenantId()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (null == current)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledInternalError, "No SPServiceContext available.");
		}
		return current.SiteSubscriptionId.Id;
	}

	private static Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment GetEnvironment()
	{
		string text = string.Empty;
		using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Office Server\\16.0\\Directory"))
		{
			if (registryKey != null)
			{
				text = registryKey.GetValue("ConfigurationPath", null) as string;
			}
		}
		if (string.IsNullOrWhiteSpace(text))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledInternalError, "ConfigurationPath not available in MOSSRegistryRoot.");
		}
		int num = text.IndexOf("client_");
		if (-1 == num)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledInternalError, "ConfigurationPath does not contain substring client_");
		}
		string text2 = text.Substring(num + "client_".Length, text.IndexOf(".config") - num - "client_".Length);
		if (string.IsNullOrWhiteSpace(text2))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledInternalError, "Couldn't obtain current service environment info.");
		}
		try
		{
			return ServiceEnvDictionary[text2.ToLower()];
		}
		catch (Exception ex)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "SharePointOmUtilities.GetEnvironment: Failed. Unknown environment name: {0}. Exception: msg=[{1}] stackTrace=[{2}]", new object[3] { text2, ex.Message, ex.StackTrace });
			ULS.SendTraceTag(7444566u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, output);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveEnabledInternalError, "Unknown environment name.");
		}
	}
}
