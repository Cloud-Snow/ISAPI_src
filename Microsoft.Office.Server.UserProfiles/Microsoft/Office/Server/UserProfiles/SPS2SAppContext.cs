using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPS2SAppContext
{
	internal class SPS2SAppContextStatistics
	{
		public int NumberOfQueries;

		public int NumberOfRemoteFarms;

		public int NumberOfClientsCreated;

		private readonly Dictionary<Uri, int> farmRequests = new Dictionary<Uri, int>();

		public void IncrementQueryCount(Uri farmUrl)
		{
			checked
			{
				if (!farmRequests.ContainsKey(farmUrl))
				{
					NumberOfRemoteFarms++;
					farmRequests.Add(farmUrl, 1);
				}
				else
				{
					farmRequests[farmUrl]++;
				}
				NumberOfQueries++;
			}
		}

		public void IncrementClientCount()
		{
			checked
			{
				NumberOfClientsCreated++;
			}
		}

		public void LogAndReset()
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.AppendFormat("Queries({0});Farms({1});Clients({2})", NumberOfQueries, NumberOfRemoteFarms, NumberOfClientsCreated);
			ULS.SendTraceTag(1578625u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPS2SAppContext.LogStatistics: " + stringBuilder.ToString());
			ULS.SendTraceTag(1578626u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Query Breakdown:");
			foreach (Uri key in farmRequests.Keys)
			{
				ULS.SendTraceTag(1578627u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPS2SAppContext.LogStatistics: {0} queries to {1}", farmRequests[key], key);
			}
			NumberOfQueries = (NumberOfRemoteFarms = (NumberOfClientsCreated = 0));
			farmRequests.Clear();
		}
	}

	internal class RecursiveSetting : IDisposable
	{
		private bool m_oldValue;

		private Microsoft.Office.Server.UserProfiles.SPS2SAppContext m_context;

		public RecursiveSetting(Microsoft.Office.Server.UserProfiles.SPS2SAppContext context, bool newValue = true)
		{
			m_context = context;
			m_oldValue = context.AllowRecursive;
			m_context.AllowRecursive = newValue;
		}

		public void Dispose()
		{
			m_context.AllowRecursive = m_oldValue;
		}
	}

	private const string InternalContextKey = "_Microsoft.Office.Server.SPS2SAppContext_";

	private const string InternalAppIdFmt = "{0}@{1}";

	public const string InternalApplicationId_Name = "microsoft.sharepoint";

	public const string InternalApplicationId_Pid = "00000003-0000-0ff1-ce00-000000000000";

	private SPS2SAppContextStatistics m_statistics = new SPS2SAppContextStatistics();

	public static string InternalApplicationId
	{
		get
		{
			if (SPSecurityTokenServiceManager.Local.PidEnabled)
			{
				return "00000003-0000-0ff1-ce00-000000000000";
			}
			return "microsoft.sharepoint";
		}
	}

	public bool AllowRecursive { get; protected set; }

	public SPS2SAppContextStatistics Statistics => m_statistics;

	public static bool IsOAuthRequest => SPAppRequestContext.Current != null;

	public static bool HasFullControl
	{
		get
		{
			if (SPAppRequestContext.Current != null)
			{
				if (SPServiceContext.Current != null)
				{
					return SPAppRequestContext.Current.HasFullControl(SPServiceContext.Current);
				}
				return false;
			}
			return true;
		}
	}

	public static Microsoft.Office.Server.UserProfiles.SPS2SAppContext Current => GetContext();

	public static Microsoft.Office.Server.UserProfiles.SPS2SAppContext CurrentOrThrow
	{
		get
		{
			Microsoft.Office.Server.UserProfiles.SPS2SAppContext context = GetContext();
			if (context == null)
			{
				throw new Microsoft.Office.Server.UserProfiles.SPS2SAppContextException(SPUtility.GetLocalizedString("$Resources:osrvcore,SPS2SAppException_ContextNull", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
			}
			return context;
		}
	}

	public static SPAppPrincipal GetAppPrincipal(SPWeb hostWeb)
	{
		return GetAppPrincipal(hostWeb, SPAppPrincipalName.CreateFromAppPrincipalIdentifier("00000003-0000-0ff1-ce00-000000000000"));
	}

	public static SPAppPrincipal GetAppPrincipal(SPWeb hostWeb, string appIdentifier)
	{
		return GetAppPrincipal(hostWeb, SPAppPrincipalName.CreateFromAppPrincipalIdentifier(appIdentifier));
	}

	private static SPAppPrincipal GetAppPrincipal(SPWeb hostWeb, SPAppPrincipalName appPrincipalName)
	{
		SPAppPrincipalManager manager = SPAppPrincipalManager.GetManager(hostWeb);
		return manager.LookupAppPrincipal(SPAppPrincipalIdentityProvider.External, appPrincipalName);
	}

	internal ClientContext GetClientContext(Uri url, bool appOnly)
	{
		return GetClientContext(url, appOnly, SPServiceContext.Current, null);
	}

	internal ClientContext GetClientContext(Uri url, bool appOnly, SPServiceContext serviceContext, SPUserToken userToken)
	{
		SPServiceContextScope sPServiceContextScope = null;
		ClientContext ctx = null;
		try
		{
			if (appOnly)
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					ctx = GetClientContext(url, appOnly: false, serviceContext, userToken);
				});
			}
			else
			{
				if (userToken != null)
				{
					if (!(serviceContext != null))
					{
						ULS.SendTraceTag(2412888u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPS2SAppContext.GetClientContext: SPServiceContext is not available. Aborting S2S call");
						throw new InvalidOperationException();
					}
					sPServiceContextScope = new SPServiceContextScope(serviceContext);
				}
				m_statistics.IncrementClientCount();
				ctx = new ClientContext(url.ToString());
				SPIdentityContext sPIdentityContext;
				if (userToken != null)
				{
					sPIdentityContext = SPIdentityContext.Create(userToken);
					ULS.SendTraceTag(2412889u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Impersonating user for S2S call: {0}", sPIdentityContext.ToString());
				}
				else
				{
					sPIdentityContext = SPIdentityContext.Current;
				}
				ctx.Credentials = SPOAuth2BearerCredentials.Create(sPIdentityContext);
				ctx.FormDigestHandlingEnabled = false;
				ctx.ExecutingWebRequest += delegate(object sender, WebRequestEventArgs args)
				{
					m_statistics.IncrementQueryCount(url);
					Guid guid = Guid.NewGuid();
					ULS.SendTraceTag(1578628u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, string.Concat("SPS2SAppContext: Executing remote query to ", url, " with SourceID ", guid.ToString("d")));
					args.WebRequestExecutor.RequestHeaders.Add("SourceID", guid.ToString("d"));
					if (!AllowRecursive && IsOAuthRequest && Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyPrivateAPIAccess())
					{
						throw new Microsoft.Office.Server.UserProfiles.SPS2SAppContextException(SPUtility.GetLocalizedString("$Resources:osrvcore,SPS2SAppException_RecursiveOperationDetected", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
					}
					args.WebRequestExecutor.RequestHeaders.Add(HttpRequestHeader.Authorization, "Bearer");
				};
			}
		}
		finally
		{
			sPServiceContextScope?.Dispose();
		}
		return ctx;
	}

	public RecursiveSetting AllowRecursionScope(bool allow = true)
	{
		return new RecursiveSetting(this, allow);
	}

	internal SPS2SAppContext()
	{
		m_statistics = new SPS2SAppContextStatistics();
	}

	public static Microsoft.Office.Server.UserProfiles.SPS2SAppContext GetContext()
	{
		Microsoft.Office.Server.UserProfiles.SPS2SAppContext sPS2SAppContext = null;
		if (!SPThreadContext.Items.Contains("_Microsoft.Office.Server.SPS2SAppContext_"))
		{
			sPS2SAppContext = new Microsoft.Office.Server.UserProfiles.SPS2SAppContext();
			SPThreadContext.Set("_Microsoft.Office.Server.SPS2SAppContext_", sPS2SAppContext);
		}
		else
		{
			sPS2SAppContext = (Microsoft.Office.Server.UserProfiles.SPS2SAppContext)SPThreadContext.Get("_Microsoft.Office.Server.SPS2SAppContext_");
		}
		return sPS2SAppContext;
	}
}
