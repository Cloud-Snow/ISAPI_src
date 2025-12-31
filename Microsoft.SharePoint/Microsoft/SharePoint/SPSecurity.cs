using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.Configuration;
using System.Web.Security;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.UserCode;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint;

/// <summary>Provides static security management properties and methods. </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPSecurity
{
	public class SuppressAccessDeniedRedirectInScope : IDisposable
	{
		private bool originalCatchAccessDeniedSetting;

		private bool disposed;

		public SuppressAccessDeniedRedirectInScope()
		{
			originalCatchAccessDeniedSetting = CatchAccessDeniedException;
			CatchAccessDeniedException = false;
		}

		public void Dispose()
		{
			if (!disposed)
			{
				disposed = true;
				CatchAccessDeniedException = originalCatchAccessDeniedSetting;
				GC.SuppressFinalize(this);
			}
		}
	}

	internal class SuppressFarmAdminCheckInScope : IDisposable
	{
		private bool previousValue;

		private bool disposed;

		public SuppressFarmAdminCheckInScope()
		{
			previousValue = SuppressFarmAdminCheck;
			SuppressFarmAdminCheck = true;
		}

		public void Dispose()
		{
			if (!disposed)
			{
				SuppressFarmAdminCheck = previousValue;
				disposed = true;
				GC.SuppressFinalize(this);
			}
		}
	}

	internal class SPPermissionsAdded
	{
		internal SPBasePermissions Permissions { get; set; }
	}

	[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public sealed class GrantAdditionalPermissionsInScope : IDisposable
	{
		private SPBasePermissions m_permsAddedSav;

		private SPPermissionsAdded m_paSav;

		private bool m_bDisposed;

		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		public GrantAdditionalPermissionsInScope(SPBasePermissions permsAdded)
		{
			m_paSav = PermissionsAdded;
			m_permsAddedSav = m_paSav.Permissions;
			m_paSav.Permissions = permsAdded;
		}

		public void Dispose()
		{
			if (!m_bDisposed)
			{
				m_bDisposed = true;
				m_paSav.Permissions = m_permsAddedSav;
				GC.SuppressFinalize(this);
			}
		}
	}

	/// <summary>Represents methods that are passed to <see cref="M:Microsoft.SharePoint.SPSecurity.RunWithElevatedPrivileges(Microsoft.SharePoint.SPSecurity.CodeToRunElevated)" />, so that the methods can run with Full Control privileges even if the current user does not otherwise have Full Control. </summary>
	public delegate void CodeToRunElevated();

	internal delegate void CodeToRunWithElevatedSiteOnly(SPSite elevatedSite);

	internal delegate void CodeToRunWithElevatedSite(SPSite elevatedSite, SPWeb elevatedWeb);

	private struct SPOperationEntry
	{
		public SPOperationCode m_code;

		public SPOperationType m_type;

		public bool m_bSiteAdmin;

		public bool m_bSlowOprations;

		public SPBasePermissions m_perm;

		public SPOperationEntry(SPOperationCode code, SPOperationType type, bool bSiteAdmin, bool bSlowOprations, SPBasePermissions perm)
		{
			m_code = code;
			m_type = type;
			m_bSiteAdmin = bSiteAdmin;
			m_perm = perm;
			m_bSlowOprations = bSlowOprations;
		}
	}

	private enum SPOperationType
	{
		DatabaseRead,
		DatabaseWrite
	}

	internal enum SPOperationCode
	{
		Min = 0,
		GetCheckedOutFiles = 0,
		TakeOverCheckedOutFiles = 1,
		SetWebNavigationUseShared = 2,
		GetWebExtendedProperties = 3,
		ManageFeature = 4,
		AccessFeatureListAndProps = 5,
		ManageWebFeature = 6,
		ManageSiteUserCustomAction = 7,
		ManageWebUserCustomAction = 8,
		ManageListUserCustomAction = 9,
		ReadUserCustomActions = 10,
		UpdateWebUserResources = 11,
		UpdateListUserResources = 12,
		OpenObject = 13,
		ExportWebUserResources = 14,
		ReadOnlyNoPermissionCheck = 15,
		ReadOnlyOpenPermissionCheck = 16,
		UpgradeSite = 17,
		GetUserRegionalSettings = 18,
		Max = 19
	}

	private sealed class SPImpersonationContext : IDisposable
	{
		private IPrincipal _threadPrincipal;

		private SPApplicationPrincipalIdentity _appPrincipal;

		private SPAppPrincipalToken _appToken;

		private SPUserToken _userToken;

		private int _threadId;

		private bool _disposed;

		private readonly object _syncObject = new object();

		internal SPImpersonationContext()
		{
			_threadId = Thread.CurrentThread.ManagedThreadId;
			SaveCurrentIdentity();
		}

		public void Dispose()
		{
			lock (_syncObject)
			{
				if (_disposed)
				{
					throw new ObjectDisposedException("SPImpersonationContext");
				}
				_disposed = true;
				if (Thread.CurrentThread.ManagedThreadId != _threadId)
				{
					throw new InvalidOperationException("Impersonation context must be disposed on the managed thread where it was created.");
				}
				RestoreCurrentIdentity();
			}
		}

		private void SaveCurrentIdentity()
		{
			_threadPrincipal = Thread.CurrentPrincipal;
			_appPrincipal = ApplicationPrincipal;
			_appToken = CurrentAppPrincipalToken;
			_userToken = s_UserToken;
		}

		private void RestoreCurrentIdentity()
		{
			Thread.CurrentPrincipal = _threadPrincipal;
			ApplicationPrincipal = _appPrincipal;
			SetCurrentAppPrincipalToken(_appToken);
			s_UserToken = _userToken;
		}
	}

	internal struct IdentityLoggingInfo
	{
		public string Name;

		public string Sid;
	}

	private sealed class SPAppPrincipalSuppressionScope : IDisposable
	{
		private SPAppPrincipalTokenScope m_principalTokenScope;

		private SPAppRequestContext m_previousAppRequestContext;

		private bool m_disposed;

		public SPAppPrincipalSuppressionScope()
		{
			m_previousAppRequestContext = SPAppRequestContext.PeekCurrent();
			m_principalTokenScope = new SPAppPrincipalTokenScope(null, suppress: true);
			SPAppRequestContext.SetCurrent(null);
		}

		public void Dispose()
		{
			if (!m_disposed)
			{
				if (SPAppRequestContext.PeekCurrent() != null)
				{
					ULS.SendTraceTag(2359307u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "The current app principal token is not null.");
					throw new InvalidOperationException();
				}
				SPAppRequestContext.SetCurrent(m_previousAppRequestContext);
				m_principalTokenScope.Dispose();
				m_disposed = true;
			}
		}
	}

	private class SPAppPrincipalTokenScope : IDisposable
	{
		private SPAppPrincipalToken m_previousToken;

		private SPAppPrincipalToken m_token;

		private bool m_previousSuppressed;

		private bool m_disposed;

		public SPAppPrincipalTokenScope(SPAppPrincipalToken token, bool suppress)
		{
			if (suppress && token != null)
			{
				ULS.SendTraceTag(1392907u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "The app principal token is suppressed, but the app principal token is not null.");
				throw SPUtility.GetStandardArgumentException("token");
			}
			m_previousToken = CurrentAppPrincipalToken;
			m_previousSuppressed = CurrentAppPrincipalTokenSuppressed;
			if (m_previousSuppressed && m_previousToken != null)
			{
				ULS.SendTraceTag(1392908u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "The current app principal token is suppressed, but the current app principal token is not null.");
				throw new InvalidOperationException();
			}
			m_token = token;
			SetCurrentAppPrincipalToken(token);
			CurrentAppPrincipalTokenSuppressed = suppress;
		}

		public void Dispose()
		{
			if (!m_disposed)
			{
				if (m_token != CurrentAppPrincipalToken)
				{
					ULS.SendTraceTag(2359308u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.High, "The current app principal token is not same as the one stored.");
					throw new InvalidOperationException();
				}
				SetCurrentAppPrincipalToken(m_previousToken);
				CurrentAppPrincipalTokenSuppressed = m_previousSuppressed;
				m_disposed = true;
			}
		}
	}

	internal class SPAppAllowRunAsSystemAccountScope : IDisposable
	{
		private bool m_previousAllowRunAsSystemAccount;

		[ThreadStatic]
		private static bool allowRunAsSystemAccount;

		private bool m_disposed;

		internal static bool AllowRunAsSystemAccount
		{
			get
			{
				return allowRunAsSystemAccount;
			}
			private set
			{
				allowRunAsSystemAccount = value;
			}
		}

		public SPAppAllowRunAsSystemAccountScope()
		{
			m_previousAllowRunAsSystemAccount = AllowRunAsSystemAccount;
			AllowRunAsSystemAccount = true;
			ULS.SendTraceTag(4063263u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Entering Allow Run as System Account scope for apps. Previous value was {0}", m_previousAllowRunAsSystemAccount);
		}

		public void Dispose()
		{
			if (!m_disposed)
			{
				AllowRunAsSystemAccount = m_previousAllowRunAsSystemAccount;
				m_disposed = true;
			}
		}
	}

	internal const SPBasePermissions ApplicationPrincipalDefaultMaxRights = SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ApproveItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.DeleteVersions | SPBasePermissions.CancelCheckout | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.BrowseUserInfo | SPBasePermissions.UseRemoteAPIs;

	private const string strCatchAccessDenied = "CatchAccessDenied";

	private const string SHAREPOINT_SYSTEM_LOGIN = "SHAREPOINT\\system";

	private const string SPAppPrincipalTokenThreadContextKey = "_SPAppPrincipalToken";

	private const string SPAppPrincipalTokenSuppressedThreadContextKey = "_SPAppPrincipalTokenSuppressed";

	private const string SPAppPrincipalIdentityContextKey = "_SPAppPrincipalIdentity";

	private static bool m_bWebConfigLoaded;

	private static AuthenticationMode m_AuthMode = AuthenticationMode.Windows;

	private static TimeSpan m_FormsAuthenticationTimeout;

	private static bool m_AllowAnonymous = true;

	private static object m_Lock = new object();

	internal static string CookieWssKeepSessionAuthenticated = "WSS_KeepSessionAuthenticated";

	internal static string CookieWssKeepAuthenticated = "MSOWebPartPage_AnonymousAccessCookie";

	internal static int CookieExpirationMinutes = 30;

	[ThreadStatic]
	private static int s_ImpersonateSelfCount;

	internal static string SuppressFarmAdminCheckKey = "SPSecurity.SuppressFarmAdminCheckInScope";

	[ThreadStatic]
	private static SPPermissionsAdded s_pa;

	private static bool? m_bProcessIdIsGlobalAdmin = null;

	internal static bool? s_AdministrationAllowedInCurrentProcess = null;

	private static bool? s_RunningInSecurityTokenServiceContext = null;

	private static SPOperationEntry[] vrgspoe = new SPOperationEntry[19]
	{
		new SPOperationEntry(SPOperationCode.Min, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: true, SPBasePermissions.CancelCheckout),
		new SPOperationEntry(SPOperationCode.TakeOverCheckedOutFiles, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.CancelCheckout),
		new SPOperationEntry(SPOperationCode.SetWebNavigationUseShared, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageLists),
		new SPOperationEntry(SPOperationCode.GetWebExtendedProperties, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.Open),
		new SPOperationEntry(SPOperationCode.ManageFeature, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageWeb),
		new SPOperationEntry(SPOperationCode.AccessFeatureListAndProps, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.EmptyMask),
		new SPOperationEntry(SPOperationCode.ManageWebFeature, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageWeb),
		new SPOperationEntry(SPOperationCode.ManageSiteUserCustomAction, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageWeb),
		new SPOperationEntry(SPOperationCode.ManageWebUserCustomAction, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageWeb),
		new SPOperationEntry(SPOperationCode.ManageListUserCustomAction, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageLists),
		new SPOperationEntry(SPOperationCode.ReadUserCustomActions, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.EmptyMask),
		new SPOperationEntry(SPOperationCode.UpdateWebUserResources, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageWeb),
		new SPOperationEntry(SPOperationCode.UpdateListUserResources, SPOperationType.DatabaseWrite, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageLists),
		new SPOperationEntry(SPOperationCode.OpenObject, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.Open),
		new SPOperationEntry(SPOperationCode.ExportWebUserResources, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.ManageWeb),
		new SPOperationEntry(SPOperationCode.ReadOnlyNoPermissionCheck, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.EmptyMask),
		new SPOperationEntry(SPOperationCode.ReadOnlyOpenPermissionCheck, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.Open),
		new SPOperationEntry(SPOperationCode.UpgradeSite, SPOperationType.DatabaseWrite, bSiteAdmin: true, bSlowOprations: false, SPBasePermissions.ManageWeb),
		new SPOperationEntry(SPOperationCode.GetUserRegionalSettings, SPOperationType.DatabaseRead, bSiteAdmin: false, bSlowOprations: false, SPBasePermissions.BrowseUserInfo)
	};

	[ThreadStatic]
	private static SPUserToken s_UserToken;

	[ThreadStatic]
	private static SPUserToken s_OriginatingUserToken;

	private static bool m_bProcessInfoLoaded;

	private static string m_strProcessName;

	private static int m_ProcessId;

	private static IdentityLoggingInfo s_ProcessIdentityLoggingInfo;

	internal static bool ImpersonatingSelf => s_ImpersonateSelfCount > 0;

	/// <summary>Gets the user authentication mode for the SharePoint deployment.</summary>
	/// <returns>An <see cref="T:System.Web.Configuration.AuthenticationMode" /> that specifies whether the SharePoint deployment is using Windows, Windows Live (formerly Passport), Microsoft ASP.NET 2.0 Forms-based, or custom authentication of users.</returns>
	public static AuthenticationMode AuthenticationMode
	{
		get
		{
			InitWebConfig();
			AuthenticationMode result = m_AuthMode;
			if (AuthenticationMode.Windows != m_AuthMode && ImpersonatingSelf)
			{
				result = AuthenticationMode.Windows;
			}
			return result;
		}
	}

	internal static TimeSpan FormsAuthenticationTimeout
	{
		get
		{
			InitWebConfig();
			return m_FormsAuthenticationTimeout;
		}
	}

	internal static bool UseMembershipUserKey => true;

	/// <summary>Gets or sets a value indicating whether "access denied" exceptions within page requests are caught and handled by Windows SharePoint Services 3.0.</summary>
	/// <returns>true if the exceptions are handled by Windows SharePoint Services 3.0; otherwise, false. The default is true.</returns>
	public static bool CatchAccessDeniedException
	{
		get
		{
			HttpContext current = HttpContext.Current;
			if (current == null)
			{
				return false;
			}
			string text = (string)current.Items["CatchAccessDenied"];
			if (!string.IsNullOrEmpty(text))
			{
				return text.Equals("TRUE", StringComparison.InvariantCulture);
			}
			return true;
		}
		set
		{
			HttpContext current = HttpContext.Current;
			if (current != null)
			{
				current.Items["CatchAccessDenied"] = (value ? "TRUE" : "FALSE");
			}
		}
	}

	internal static bool SuppressFarmAdminCheck
	{
		get
		{
			object obj = SPThreadContext.Get(SuppressFarmAdminCheckKey);
			if (obj == null || !(obj is bool))
			{
				return false;
			}
			return (bool)obj;
		}
		set
		{
			SPThreadContext.Set(SuppressFarmAdminCheckKey, value);
		}
	}

	internal static SPPermissionsAdded PermissionsAdded
	{
		get
		{
			if (s_pa == null)
			{
				s_pa = new SPPermissionsAdded();
			}
			return s_pa;
		}
	}

	/// <summary>Gets a value indicating whether anonymous users can access the current Windows SharePoint Services 3.0 site.</summary>
	/// <returns>true if anonymous users can access the current Windows SharePoint Services 3.0 site; otherwise, false. The default is true.</returns>
	public static bool WebConfigAllowsAnonymous
	{
		get
		{
			InitWebConfig();
			return m_AllowAnonymous;
		}
	}

	internal static bool ProcessIdIsGlobalAdmin
	{
		get
		{
			if (m_bProcessIdIsGlobalAdmin.HasValue)
			{
				return m_bProcessIdIsGlobalAdmin.Value;
			}
			return false;
		}
	}

	internal static bool AdministrationAllowedInCurrentProcess
	{
		get
		{
			if (!s_AdministrationAllowedInCurrentProcess.HasValue)
			{
				string processName = ProcessName;
				if (SPUtility.StsCompareStrings(processName, "SPUCHostService") || SPUtility.StsCompareStrings(processName, "SPUCWorkerProcess") || SPUtility.StsCompareStrings(processName, "SPUCWorkerProcessProxy"))
				{
					s_AdministrationAllowedInCurrentProcess = false;
				}
				else
				{
					s_AdministrationAllowedInCurrentProcess = true;
				}
			}
			return s_AdministrationAllowedInCurrentProcess.Value;
		}
	}

	internal static bool RunningInSecurityTokenServiceContext
	{
		get
		{
			if (!s_RunningInSecurityTokenServiceContext.HasValue)
			{
				string iisApplicationPoolName = null;
				try
				{
					RunWithElevatedPrivileges(delegate
					{
						iisApplicationPoolName = Environment.GetEnvironmentVariable("APP_POOL_ID", EnvironmentVariableTarget.Process);
					});
					if (string.IsNullOrEmpty(iisApplicationPoolName))
					{
						ULS.SendTraceTag(6366477u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Value for application pool name is null or empty.");
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6296132u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Exception while initializing RunningInSecurityTokenServiceContext. Exception: '{0}'.", ex.ToString());
					iisApplicationPoolName = null;
				}
				if (iisApplicationPoolName != null && string.Equals(iisApplicationPoolName, "SecurityTokenServiceApplicationPool", StringComparison.OrdinalIgnoreCase))
				{
					s_RunningInSecurityTokenServiceContext = true;
				}
				else
				{
					s_RunningInSecurityTokenServiceContext = false;
				}
				ULS.SendTraceTag(6296133u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Initializing RunningInSecurityTokenServiceContext. Value: '{0}'.", s_RunningInSecurityTokenServiceContext.Value);
			}
			return s_RunningInSecurityTokenServiceContext.Value;
		}
	}

	private static SPUserToken UserToken => s_UserToken;

	internal static bool RunAsUserInProgress => s_UserToken != null;

	internal static SPUserToken OriginatingUserToken => s_OriginatingUserToken;

	internal static SPApplicationPrincipalIdentity ApplicationPrincipal
	{
		get
		{
			return SPThreadContext.Items["SPSecurity_ApplicationPrincipal"] as SPApplicationPrincipalIdentity;
		}
		set
		{
			SPThreadContext.Items["SPSecurity_ApplicationPrincipal"] = value;
		}
	}

	internal static string ProcessName
	{
		get
		{
			if (!m_bProcessInfoLoaded)
			{
				InitProcessInfo();
			}
			return m_strProcessName;
		}
	}

	internal static int ProcessId
	{
		get
		{
			if (!m_bProcessInfoLoaded)
			{
				InitProcessInfo();
			}
			return m_ProcessId;
		}
	}

	private static IdentityLoggingInfo ProcessIdentityLoggingInfo
	{
		get
		{
			if (!m_bProcessInfoLoaded)
			{
				InitProcessInfo();
			}
			return s_ProcessIdentityLoggingInfo;
		}
	}

	internal static SPAppPrincipalToken CurrentAppPrincipalToken => SPThreadContext.Get("_SPAppPrincipalToken") as SPAppPrincipalToken;

	internal static bool CurrentAppPrincipalTokenSuppressed
	{
		get
		{
			object obj = SPThreadContext.Get("_SPAppPrincipalTokenSuppressed");
			if (obj == null)
			{
				return false;
			}
			return (bool)obj;
		}
		private set
		{
			SPThreadContext.Set("_SPAppPrincipalTokenSuppressed", value);
		}
	}

	private static void InitWebConfig()
	{
		if (m_bWebConfigLoaded || HttpContext.Current == null)
		{
			return;
		}
		lock (m_Lock)
		{
			if (m_bWebConfigLoaded)
			{
				return;
			}
			Microsoft.SharePoint.Utilities.SecurityContext.RunAsProcess(delegate
			{
				try
				{
					AuthenticationSection authenticationSection = (AuthenticationSection)WebConfigurationManager.GetSection("system.web/authentication", "/");
					m_AuthMode = authenticationSection.Mode;
					AuthorizationSection authorizationSection = (AuthorizationSection)WebConfigurationManager.GetSection("system.web/authorization");
					foreach (AuthorizationRule rule in authorizationSection.Rules)
					{
						if (rule.Users.Contains("?") && rule.Action == AuthorizationRuleAction.Deny)
						{
							m_AllowAnonymous = false;
							break;
						}
					}
					if (m_AuthMode == AuthenticationMode.Forms && authenticationSection.Forms != null)
					{
						m_FormsAuthenticationTimeout = authenticationSection.Forms.Timeout;
					}
				}
				catch (InvalidOperationException)
				{
					m_AuthMode = AuthenticationMode.Windows;
				}
				m_bWebConfigLoaded = true;
			});
		}
	}

	internal static void SetListInHttpContext(HttpContext context, string listGuid)
	{
		if (context != null && CatchAccessDeniedException && !string.IsNullOrEmpty(listGuid))
		{
			context.Items["CatchAccessDeniedType"] = SPObjectType.List;
			context.Items["CatchAccessDeniedName"] = listGuid;
		}
	}

	internal static string GetRolesForUser(out uint roleCount)
	{
		GetRolesForUser(out roleCount, out var roles);
		return roles;
	}

	internal static void GetRolesForUser(out uint roleCount, out string roles)
	{
		IIdentity currentUserIdentity = SPUtilityInternal.CurrentUserIdentity;
		if (currentUserIdentity.IsAuthenticated && !(currentUserIdentity is WindowsIdentity) && Roles.Enabled)
		{
			GetRolesForUser(null, currentUserIdentity.Name, out roleCount, out roles);
			return;
		}
		roleCount = 0u;
		roles = null;
	}

	internal static string GetClaimsUserEmail()
	{
		try
		{
			if (Thread.CurrentPrincipal != null && Thread.CurrentPrincipal.Identity is IClaimsIdentity)
			{
				SPIdentityContext current = SPIdentityContext.Current;
				if (current != null)
				{
					IEnumerable<Claim> smtpClaims = current.GetSmtpClaims();
					Claim claim = smtpClaims.FirstOrDefault();
					if (claim != null)
					{
						return claim.Value;
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3495186u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Exception getting email claim. Exception: '{0}'. Stack: '{1}'.", ex, ex.StackTrace);
		}
		return string.Empty;
	}

	internal static Guid GetClaimsUserSubscriptionId()
	{
		SPFarm local = SPFarm.Local;
		if (!(local != null) || (local.ServerDebugFlags.Contains(1029) && local.ServerDebugFlags.Contains(1034)))
		{
			return Guid.Empty;
		}
		SPServiceContext cachedContext = SPServiceContext.CachedContext;
		Guid result = Guid.Empty;
		if (cachedContext != null)
		{
			result = cachedContext.SiteSubscriptionId.Id;
		}
		else if (HttpContext.Current != null)
		{
			SPWeb sPWeb = SPControl.TryGetContextWeb(HttpContext.Current);
			if (sPWeb != null && sPWeb.Site.SiteSubscription != null)
			{
				result = sPWeb.Site.SiteSubscription.Id.Id;
			}
		}
		return result;
	}

	internal static void GetRolesForUser(string roleManagerName, string userName, out uint roleCount, out string roles)
	{
		string text = roleManagerName?.ToLower(CultureInfo.InvariantCulture);
		roleCount = 0u;
		roles = null;
		try
		{
			string[] rolesForUser;
			if (text == null)
			{
				rolesForUser = Roles.GetRolesForUser(userName);
				text = Roles.Provider.Name.ToLower(CultureInfo.InvariantCulture);
			}
			else
			{
				rolesForUser = Roles.Providers[text].GetRolesForUser(userName);
			}
			roleCount = (uint)rolesForUser.Length;
			roles = GetRolesString(text, rolesForUser);
		}
		catch (Exception ex)
		{
			if (text == null)
			{
				ULS.SendTraceTag(2187718u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Exception getting roles. Exception: '{0}'. Stack: '{1}'.", ex, ex.StackTrace);
				return;
			}
			if (string.Equals(text, "c", StringComparison.OrdinalIgnoreCase))
			{
				try
				{
					string[] rolesForUserBestEffort = SPClaimsAuthRoleProvider.GetRolesForUserBestEffort(userName);
					roleCount = (uint)rolesForUserBestEffort.Length;
					roles = GetRolesString(text, rolesForUserBestEffort);
					return;
				}
				catch
				{
					SPUserUtility.ReportMissingProvider(text, isRole: true);
					return;
				}
			}
			SPUserUtility.ReportMissingProvider(text, isRole: true);
		}
	}

	internal static string GetRolesString(string providerName, string[] roleNames)
	{
		int num = roleNames.Length;
		if (num > 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			for (int i = 0; i < num; i++)
			{
				stringBuilder.Append(providerName);
				stringBuilder.Append(":");
				stringBuilder.Append(roleNames[i].ToLower(CultureInfo.InvariantCulture));
				stringBuilder.Append(",");
			}
			return stringBuilder.ToString();
		}
		return null;
	}

	internal static string ResolveUser(string userName, ref string displayName, ref byte[] sidBytes)
	{
		string empty = string.Empty;
		if (string.IsNullOrEmpty(userName))
		{
			throw new SPException(SPResource.GetString("PolicyNamesNotGiven"));
		}
		if (!userName.Contains(":"))
		{
			SecurityIdentifier securityIdentifier = null;
			try
			{
				securityIdentifier = (SecurityIdentifier)new NTAccount(userName).Translate(typeof(SecurityIdentifier));
				empty = securityIdentifier.Translate(typeof(NTAccount)).Value;
			}
			catch (IdentityNotMappedException)
			{
				throw new SPException(SPResource.GetString("PolicyUserNotFound"));
			}
			if (string.IsNullOrEmpty(displayName))
			{
				try
				{
					displayName = SPUtility.GetFullNameFromLoginEx(empty, out var bIsDL);
					if (bIsDL)
					{
						throw new SPException(SPResource.GetString("PolicyNoDL"));
					}
				}
				catch
				{
				}
				if (string.IsNullOrEmpty(displayName))
				{
					displayName = empty;
				}
			}
			sidBytes = new byte[securityIdentifier.BinaryLength];
			securityIdentifier.GetBinaryForm(sidBytes, 0);
		}
		else
		{
			sidBytes = null;
			if (string.IsNullOrEmpty(displayName))
			{
				displayName = SPUtility.GetAccountName(userName);
			}
			empty = userName.ToLowerInvariant();
		}
		if (empty.Length > 251 || displayName.Length > 255)
		{
			throw new SPException(SPResource.GetString("PolicyValuesTooLong"));
		}
		return empty;
	}

	internal static byte[] GetSidFromAccountName(string accountName)
	{
		SecurityIdentifier securityIdentifier = ((!SPUtility.StsCompareStrings(accountName, "SHAREPOINT\\system")) ? ((SecurityIdentifier)new NTAccount(accountName).Translate(typeof(SecurityIdentifier))) : new SecurityIdentifier(WellKnownSidType.NullSid, null));
		byte[] array = new byte[securityIdentifier.BinaryLength];
		securityIdentifier.GetBinaryForm(array, 0);
		return array;
	}

	internal static bool IsRole(string login, SPWebApplication webapp)
	{
		if (SPUser.IsWindowsAccount(login))
		{
			return false;
		}
		if (null != webapp)
		{
			if (Roles.RoleExists(login))
			{
				return true;
			}
			foreach (SPIisSettings value in webapp.IisSettings.Values)
			{
				string membershipProviderName = value.MembershipProviderName;
				if (membershipProviderName != null && Roles.Providers[membershipProviderName].RoleExists(login))
				{
					return true;
				}
			}
		}
		return false;
	}

	private static void CodeToRunElevatedWrapper(object state)
	{
		((CodeToRunElevated)state)();
	}

	internal static void BlockNonadministrativeCallers()
	{
		if (!AdministrationAllowedInCurrentProcess)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Monitorable))
			{
				ULS.SendTraceTag(6870860u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Monitorable, "Blocked caller: {0}", SPUtility.StackTraceString(ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Monitorable));
			}
			SPFarm.CheckFlag(ServerDebugFlags.DisableBlockNonadministrativeCallers);
		}
	}

	/// <summary>Executes the specified method with Full Control rights even if the user does not otherwise have Full Control.</summary>
	/// <param name="secureCode">A <see cref="T:Microsoft.SharePoint.SPSecurity.CodeToRunElevated" /> object that represents a method that is to run with elevated rights.</param>
	[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public static void RunWithElevatedPrivileges(CodeToRunElevated secureCode)
	{
		RunWithElevatedPrivileges(CodeToRunElevatedWrapper, secureCode);
	}

	[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
	internal static void RunWithElevatedPrivileges(WaitCallback secureCode, object param)
	{
		using (CreateAppPrincipalSuppressionScope())
		{
			bool flag = false;
			SPApplicationPrincipalIdentity applicationPrincipal = ApplicationPrincipal;
			SPUserToken userToken = UserToken;
			SPUserToken originatingUserToken = OriginatingUserToken;
			if (secureCode == null)
			{
				throw new ArgumentNullException("secureCode");
			}
			try
			{
				s_UserToken = null;
				ApplicationPrincipal = null;
				EnsureOriginatingUserToken();
				s_ImpersonateSelfCount++;
				flag = true;
				ULS.SendTraceTag(8722394u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "RunWithElevated: {0}", SPUtility.StackTraceString(ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Verbose));
				Microsoft.SharePoint.Utilities.SecurityContext.RunAsProcess(delegate
				{
					if (!SPAdvApi32.UnsafeNativeMethods.Win32ImpersonateSelf(SPAdvApi32.SECURITY_IMPERSONATION_LEVEL.SecurityImpersonation))
					{
						int lastWin32Error = Marshal.GetLastWin32Error();
						throw new Win32Exception(lastWin32Error);
					}
					if (!m_bProcessIdIsGlobalAdmin.HasValue)
					{
						string processName = ProcessName;
						if (CurrentProcessIsWebServer() || CurrentProcessIsTimerService() || SPUtility.StsCompareStrings(processName, "SPUCHostService") || SPUtility.StsCompareStrings(processName, "SPUCWorkerProcess") || SPUtility.StsCompareStrings(processName, "SPUCWorkerProcessProxy"))
						{
							m_bProcessIdIsGlobalAdmin = false;
						}
						else if (null != SPFarm.Local)
						{
							m_bProcessIdIsGlobalAdmin = SPFarm.Local.CurrentUserIsAdministrator();
						}
					}
					secureCode(param);
				});
			}
			catch
			{
				if (flag)
				{
					s_ImpersonateSelfCount--;
					flag = false;
				}
				throw;
			}
			finally
			{
				s_UserToken = userToken;
				s_OriginatingUserToken = originatingUserToken;
				ApplicationPrincipal = applicationPrincipal;
				if (flag)
				{
					s_ImpersonateSelfCount--;
				}
			}
		}
	}

	internal static void RunWithElevatedSite(SPSite originalSite, CodeToRunWithElevatedSiteOnly secureCode)
	{
		if (originalSite.UserToken != null && originalSite.UserToken.IsSystemAccount && !originalSite.HasAppPrincipalContext)
		{
			secureCode(originalSite);
			return;
		}
		RunWithElevatedPrivileges(delegate
		{
			using SPSite elevatedSite = new SPSite(originalSite.ID, originalSite.Zone);
			secureCode(elevatedSite);
		});
	}

	internal static void RunWithElevatedSiteAndWeb(SPWeb originalWeb, CodeToRunWithElevatedSite secureCode)
	{
		if (originalWeb.CurrentUser != null && originalWeb.CurrentUser.ID == 1073741823 && !originalWeb.Site.HasAppPrincipalContext)
		{
			secureCode(originalWeb.Site, originalWeb);
			return;
		}
		RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(originalWeb.Site.ID, originalWeb.Site.Zone);
			using SPWeb elevatedWeb = sPSite.OpenWeb(originalWeb.ID);
			secureCode(sPSite, elevatedWeb);
		});
	}

	internal static void RunWithSystemSiteAndWeb(SPWeb originalWeb, CodeToRunWithElevatedSite secureCode)
	{
		if (originalWeb.CurrentUser != null && originalWeb.CurrentUser.ID == 1073741823 && !originalWeb.Site.HasAppPrincipalContext)
		{
			secureCode(originalWeb.Site, originalWeb);
			return;
		}
		RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(originalWeb.Site.ID, originalWeb.Site.Zone, SPUserToken.SystemAccount);
			using SPWeb sPWeb = sPSite.OpenWeb(originalWeb.ID);
			if (originalWeb.Site.AllowUnsafeUpdates)
			{
				sPSite.AllowUnsafeUpdates = true;
			}
			if (originalWeb.AllowUnsafeUpdates)
			{
				sPWeb.AllowUnsafeUpdates = true;
			}
			secureCode(sPSite, sPWeb);
		});
	}

	internal static void RunWithAllowUnsafeUpdates(SPWeb web, Action secureCode)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (secureCode == null)
		{
			throw new ArgumentNullException("secureCode");
		}
		bool allowUnsafeUpdates = web.AllowUnsafeUpdates;
		try
		{
			web.AllowUnsafeUpdates = true;
			secureCode();
		}
		catch
		{
			throw;
		}
		finally
		{
			web.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	internal static void RunWithSystemSiteAndWeb(SPItemEventProperties properties, CodeToRunWithElevatedSite secureCode)
	{
		properties.OpenSite();
		RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(properties.SiteId, properties.Zone, SPUserToken.SystemAccount);
			using SPWeb elevatedWeb = sPSite.OpenWeb(properties.RelativeWebUrl);
			secureCode(sPSite, elevatedWeb);
		});
	}

	/// <summary>Do not use. Use <see cref="M:Microsoft.SharePoint.SPSecurity.SetApplicationCredentialKey(System.Security.SecureString)" /> instead.</summary>
	/// <param name="password"></param>
	[Obsolete("Use SetApplicationCredentialKey method instead.")]
	public static void SetApplicationCendentialKey(SecureString password)
	{
		SPCredentialManager.CreateApplicationCrendentialKey(password);
	}

	public static void SetApplicationCredentialKey(SecureString password)
	{
		SPCredentialManager.CreateApplicationCrendentialKey(password);
	}

	private static bool IgnoreOperationThrottling(SPOperationCode code, SPWeb web, SPList list)
	{
		SPWebApplication webApplication = web.Site.WebApplication;
		if (webApplication.CurrentUserIgnoreThrottle())
		{
			return true;
		}
		if (code != SPOperationCode.Min)
		{
			return false;
		}
		if (list == null)
		{
			return false;
		}
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableAllowLargeManageCheckedOutFiles))
		{
			return false;
		}
		uint maxItemsPerThrottledOperation = webApplication.MaxItemsPerThrottledOperation;
		maxItemsPerThrottledOperation = Math.Max(maxItemsPerThrottledOperation, maxItemsPerThrottledOperation * 30);
		bool flag = (uint)list.ItemCount <= maxItemsPerThrottledOperation;
		if (flag)
		{
			ULS.SendTraceTag(8156484u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Allowing operation '{0}' on large list. Item count: {1}.", code, list.ItemCount);
		}
		return flag;
	}

	internal static void ValidateSecurityOnOperation(SPOperationCode code, SPSecurableObject obj)
	{
		SPWeb sPWeb = null;
		SPList sPList = null;
		bool flag = false;
		if (code < SPOperationCode.Min || code >= SPOperationCode.Max)
		{
			throw new ArgumentException();
		}
		sPWeb = obj as SPWeb;
		if (sPWeb == null)
		{
			sPList = obj as SPList;
			if (sPList == null)
			{
				if (!(obj is SPListItem sPListItem))
				{
					SPNoCheckSecurableObject sPNoCheckSecurableObject = obj as SPNoCheckSecurableObject;
					if (sPNoCheckSecurableObject == null)
					{
						throw new ArgumentException();
					}
				}
				else
				{
					sPWeb = sPListItem.Web;
				}
			}
			else
			{
				sPWeb = sPList.ParentWeb;
				flag = sPList.IsThrottled;
			}
		}
		SPOperationEntry sPOperationEntry = vrgspoe[(int)code];
		if (sPOperationEntry.m_type == SPOperationType.DatabaseWrite)
		{
			if (sPWeb == null)
			{
				throw new ArgumentException();
			}
			if (!sPWeb.ValidateFormDigest())
			{
				SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
			}
			if (SPContext.Current != null && SPContext.Current.HttpRequestContext != null && SPContext.Current.HttpRequestContext.Request != null)
			{
				HttpRequest request = SPContext.Current.HttpRequestContext.Request;
				if (!sPWeb.AllowUnsafeUpdates && request.RequestType.Equals("GET", StringComparison.OrdinalIgnoreCase))
				{
					SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
				}
			}
		}
		if (sPOperationEntry.m_bSiteAdmin)
		{
			if (sPWeb == null)
			{
				throw new ArgumentException();
			}
			if (!sPWeb.UserIsSiteAdmin)
			{
				SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
			}
		}
		else
		{
			obj.CheckPermissions(sPOperationEntry.m_perm);
		}
		if (sPOperationEntry.m_bSlowOprations && flag)
		{
			if (sPWeb == null)
			{
				throw new ArgumentException();
			}
			if (!IgnoreOperationThrottling(code, sPWeb, sPList))
			{
				throw new SPQueryThrottledException();
			}
		}
	}

	internal static SPUserCodeToken GetUserCodeToken()
	{
		SPUserCodeToken sPUserCodeToken = null;
		if (SPProxyThreadEnabler.InProxyCall)
		{
			byte[] array = (byte[])SPThreadContext.Get("SPUSERCODETOKEN_KEY");
			ULS.SendTraceTag(1719154531u, ULSCat.msoulscat_WSS_UserCode, ULSTraceLevel.Verbose, "GetUserCodeTokenFromContext Key={0}, Length={1}", SPCallContextId.Current, (array != null) ? array.Length : 0);
			if (array != null)
			{
				sPUserCodeToken = SPUserCodeToken.TryParse(array, SPUserCodeContext.Current.Salt);
				if (sPUserCodeToken == null)
				{
					throw new SPException(SPResource.GetString("InvalidUserCodeToken"));
				}
			}
		}
		return sPUserCodeToken;
	}

	internal static SPUserToken GetDefaultUserTokenForWorkerProcessProxy()
	{
		SPUserToken sPUserToken = GetDefaultUserToken();
		if (sPUserToken == null)
		{
			SPUserCodeToken userCodeToken = GetUserCodeToken();
			if (userCodeToken != null)
			{
				sPUserToken = userCodeToken.UserToken;
			}
		}
		return sPUserToken;
	}

	internal static SPUserToken GetDefaultUserToken()
	{
		if (s_UserToken != null)
		{
			return s_UserToken;
		}
		if (ApplicationPrincipal != null)
		{
			return ApplicationPrincipal.DelegatedUserToken;
		}
		return null;
	}

	[SecurityPermission(SecurityAction.Assert, Flags = SecurityPermissionFlag.ControlPrincipal)]
	private static SPUserToken GetCurrentUserToken()
	{
		if (ApplicationPrincipal != null)
		{
			return ApplicationPrincipal.DelegatedUserToken;
		}
		return GetCurrentUserTokenNoApplicationPrincipalDelegated();
	}

	[SecurityPermission(SecurityAction.Assert, Flags = SecurityPermissionFlag.ControlPrincipal)]
	internal static SPUserToken GetCurrentUserTokenNoApplicationPrincipalDelegated()
	{
		SPUserToken sPUserToken = null;
		IIdentity currentUserIdentity = SPUtilityInternal.CurrentUserIdentity;
		if (currentUserIdentity.IsAuthenticated)
		{
			byte[] token = null;
			bool flag = currentUserIdentity is WindowsIdentity;
			string bstrAppPrincipal = null;
			bool bIsHostHeaderAppPrincipal = false;
			string bstrAppPerms = string.Empty;
			if (CurrentAppPrincipalToken != null)
			{
				bstrAppPrincipal = CurrentAppPrincipalToken.Name;
				bIsHostHeaderAppPrincipal = CurrentAppPrincipalToken.IsHostHeaderAppPrincipal;
				bstrAppPerms = CurrentAppPrincipalToken.AppPrincipalPerms;
			}
			if (flag && WindowsIdentity.GetCurrent(ifImpersonating: true) == null)
			{
				try
				{
					using (((WindowsIdentity)currentUserIdentity).Impersonate())
					{
						using SPRequestAny sPRequestAny = SPFarm.RequestAny;
						token = sPRequestAny.Request.GetTokenOfCurrentUser(flag, null, null, null, 0u, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
					}
				}
				catch
				{
					throw;
				}
			}
			else
			{
				string bstrLogin = null;
				string bstrUserKey = null;
				uint roleCount = 0u;
				string bstrRoles = null;
				if (!flag)
				{
					bstrLogin = currentUserIdentity.Name.ToLowerInvariant();
					bstrRoles = GetRolesForUser(out roleCount);
					if (UseMembershipUserKey)
					{
						bstrUserKey = SPUtility.GetFullUserKeyFromLoginName(currentUserIdentity.Name);
					}
				}
				using SPRequestAny sPRequestAny2 = SPFarm.RequestAny;
				token = sPRequestAny2.Request.GetTokenOfCurrentUser(flag, bstrLogin, bstrUserKey, bstrRoles, roleCount, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
			}
			return new SPUserToken(token);
		}
		return new SPUserToken(null);
	}

	private static void EnsureOriginatingUserToken()
	{
		if (s_OriginatingUserToken == null)
		{
			if (ImpersonatingSelf || UserToken != null)
			{
				throw new InvalidOperationException();
			}
			s_OriginatingUserToken = GetCurrentUserToken();
		}
	}

	internal static void InitApplicationPrincipalAndUserPrincipal(HttpContext context)
	{
		ClearApplicationPrincipal();
		if (SPWebService.ContentService.ExternalApplicationSettings.Enabled && context != null && context.User.Identity.IsAuthenticated && context.Request.Headers["X-RequestToken"] != null)
		{
			InitApplicationPrincipalAndUserPrincipal(context.User.Identity, context.Request.Headers["X-RequestToken"]);
		}
	}

	private static void InitApplicationPrincipalAndUserPrincipal(IIdentity currentIdentity, string strRequestToken)
	{
		if (!currentIdentity.IsAuthenticated || string.IsNullOrEmpty(strRequestToken))
		{
			return;
		}
		ClientExternalApplicationRequestToken clientExternalApplicationRequestToken = ClientExternalApplicationRequestToken.TryParse(strRequestToken);
		if (clientExternalApplicationRequestToken == null || !SPExternalApplicationRequestToken.ValidateToken(currentIdentity, clientExternalApplicationRequestToken))
		{
			throw new SPException(SPResource.GetString("InvalidRequestToken"));
		}
		byte[] array = null;
		SPApplicationPrincipalInfoFromUserInfoTable sPApplicationPrincipalInfoFromUserInfoTable = new SPApplicationPrincipalInfoFromUserInfoTable();
		sPApplicationPrincipalInfoFromUserInfoTable.Id = -1;
		sPApplicationPrincipalInfoFromUserInfoTable.IsActive = false;
		sPApplicationPrincipalInfoFromUserInfoTable.Title = string.Empty;
		sPApplicationPrincipalInfoFromUserInfoTable.Email = string.Empty;
		sPApplicationPrincipalInfoFromUserInfoTable.STSToken = null;
		sPApplicationPrincipalInfoFromUserInfoTable.Flags = 0;
		SPSiteLookupInfo sPSiteLookupInfo = SPSiteCache.LookupById(clientExternalApplicationRequestToken.SiteId, SPFarm.Local);
		SPContentDatabase sPContentDatabase = SPWebService.ContentService.WebApplications[sPSiteLookupInfo.ApplicationId].ContentDatabases[sPSiteLookupInfo.DatabaseId];
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SecGetApplicationPrincipalAndUserToken(clientExternalApplicationRequestToken.SiteId, clientExternalApplicationRequestToken.ApplicationPrincipalLogOnName, (clientExternalApplicationRequestToken.UserId > 0) ? new int?(clientExternalApplicationRequestToken.UserId) : ((int?)null)))
		{
			using SqlDataReader sqlDataReader = sPContentDatabase.SqlSession.ExecuteReader(sPSqlCommand);
			if (!sqlDataReader.Read())
			{
				throw new SPException(SPResource.GetString("ApplicationPrincipalDoesNotExist"), -2130575150);
			}
			int num = 0;
			sPApplicationPrincipalInfoFromUserInfoTable.Id = sqlDataReader.GetInt32(num++);
			sPApplicationPrincipalInfoFromUserInfoTable.IsActive = sqlDataReader.GetBoolean(num++);
			sPApplicationPrincipalInfoFromUserInfoTable.Title = sqlDataReader.GetString(num++);
			sPApplicationPrincipalInfoFromUserInfoTable.Email = sqlDataReader.GetString(num++);
			sPApplicationPrincipalInfoFromUserInfoTable.STSToken = sqlDataReader.GetValue(num++) as byte[];
			sPApplicationPrincipalInfoFromUserInfoTable.Flags = sqlDataReader.GetInt32(num++);
			if ((sPApplicationPrincipalInfoFromUserInfoTable.Flags & 1) == 0)
			{
				throw new SPException(SPResource.GetString("ApplicationPrincipalDoesNotExist"), -2130575150);
			}
			if (clientExternalApplicationRequestToken.UserId > 0)
			{
				if (!sqlDataReader.NextResult())
				{
					throw new SPException(SPResource.GetString("InvalidRequestToken"));
				}
				if (sqlDataReader.Read() && !sqlDataReader.IsDBNull(0))
				{
					array = (byte[])sqlDataReader.GetValue(0);
				}
				if (array == null)
				{
					throw new SPException(SPResource.GetString("InvalidRequestToken"));
				}
			}
		}
		SPUserToken delegatedUserToken = new SPUserToken(array);
		SPUserToken currentUserTokenNoApplicationPrincipalDelegated = GetCurrentUserTokenNoApplicationPrincipalDelegated();
		if (SPControl.FreeContextObjects(HttpContext.Current))
		{
			ULS.SendTraceTag(963080558u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "There are existing context object.");
		}
		ApplicationPrincipal = new SPApplicationPrincipalIdentity(currentIdentity, currentUserTokenNoApplicationPrincipalDelegated, delegatedUserToken, sPApplicationPrincipalInfoFromUserInfoTable, clientExternalApplicationRequestToken);
	}

	[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	internal static void ClearApplicationPrincipal(bool freeContextSite)
	{
		if (ApplicationPrincipal != null)
		{
			ApplicationPrincipal = null;
			if (freeContextSite)
			{
				SPControl.FreeContextObjects(HttpContext.Current);
			}
		}
	}

	internal static void ClearApplicationPrincipal()
	{
		ClearApplicationPrincipal(freeContextSite: true);
	}

	internal static void ValidateApplicationPrincipalAgainstContextSite(SPSite site)
	{
		if (ApplicationPrincipal == null || !(ApplicationPrincipal.RequestToken.SiteId != site.ID))
		{
			return;
		}
		throw new SPException(SPResource.GetString("InvalidRequestToken"));
	}

	internal static void RunAsUser(SPUserToken userToken, CodeToRunElevated code)
	{
		RunAsUser(userToken, bResetContext: true, CodeToRunElevatedWrapper, code);
	}

	internal static void RunAsUser(SPUserToken userToken, bool bResetContext, CodeToRunElevated code)
	{
		RunAsUser(userToken, bResetContext, CodeToRunElevatedWrapper, code);
	}

	[SecurityPermission(SecurityAction.Assert, Unrestricted = true)]
	internal static void RunAsUser(SPUserToken userToken, bool bResetContext, WaitCallback code, object param)
	{
		HttpContext current = HttpContext.Current;
		IPrincipal currentPrincipal = Thread.CurrentPrincipal;
		IDictionary dictionary = null;
		SPRequestManager objectValue = null;
		SPFeatureActivationContext objectValue2 = null;
		Guid currentThreadLockerId = Guid.Empty;
		if (bResetContext && current != null)
		{
			SPWeb sPWeb = (SPWeb)current.Items["HttpHandlerSPWeb"];
			SPRequestManager instance = SPRequestManager.Instance;
			SPFeatureActivationContext current2 = SPFeatureActivationContext.Current;
			currentThreadLockerId = SPUtility.GetCurrentThreadLockerId();
			HttpContext.Current = null;
			if (sPWeb != null)
			{
				dictionary = SPThreadContext.Items;
				dictionary["ContextSPRequestAnyWeb"] = sPWeb;
			}
			objectValue = SPThreadContext.GetWithoutCreating<SPRequestManager>();
			SPThreadContext.Set(instance);
			objectValue2 = SPThreadContext.GetWithoutCreating<SPFeatureActivationContext>();
			SPThreadContext.Set(current2);
			SPUtility.SetCurrentThreadLockerId(currentThreadLockerId);
		}
		Thread.CurrentPrincipal = null;
		SPUserToken sPUserToken = null;
		SPUserToken originatingUserToken = OriginatingUserToken;
		try
		{
			sPUserToken = UserToken;
			EnsureOriginatingUserToken();
			s_UserToken = userToken;
			code(param);
		}
		catch
		{
			throw;
		}
		finally
		{
			s_UserToken = sPUserToken;
			s_OriginatingUserToken = originatingUserToken;
			Thread.CurrentPrincipal = currentPrincipal;
			if (bResetContext && current != null)
			{
				if (dictionary != null)
				{
					dictionary["ContextSPRequestAnyWeb"] = null;
				}
				SPThreadContext.Set(objectValue);
				SPThreadContext.Set(objectValue2);
				SPUtility.SetCurrentThreadLockerId(currentThreadLockerId);
				HttpContext.Current = current;
			}
		}
	}

	internal static IDisposable Impersonate(IClaimsIdentity userIdentity, SPAppPrincipalToken appPrincipalToken)
	{
		IDisposable disposable = new SPImpersonationContext();
		try
		{
			ClaimsPrincipal currentPrincipal = null;
			if (userIdentity != null)
			{
				currentPrincipal = new ClaimsPrincipal(new IClaimsIdentity[1] { userIdentity });
			}
			Thread.CurrentPrincipal = currentPrincipal;
			ApplicationPrincipal = null;
			SetCurrentAppPrincipalToken(appPrincipalToken);
			s_UserToken = null;
			return disposable;
		}
		catch
		{
			disposable.Dispose();
			throw;
		}
	}

	[SecurityPermission(SecurityAction.Assert, UnmanagedCode = true)]
	private static void InitProcessInfo()
	{
		if (m_bProcessInfoLoaded)
		{
			return;
		}
		lock (m_Lock)
		{
			if (m_bProcessInfoLoaded)
			{
				return;
			}
			Microsoft.SharePoint.Utilities.SecurityContext.RunAsProcess(delegate
			{
				Process currentProcess = Process.GetCurrentProcess();
				m_strProcessName = currentProcess.ProcessName;
				m_ProcessId = currentProcess.Id;
				m_bProcessInfoLoaded = true;
				using WindowsIdentity windowsIdentity = WindowsIdentity.GetCurrent();
				s_ProcessIdentityLoggingInfo.Name = windowsIdentity.Name;
				s_ProcessIdentityLoggingInfo.Sid = windowsIdentity.User.Value;
			});
		}
	}

	internal static bool CurrentProcessIsWebServer()
	{
		string processName = ProcessName;
		return string.Equals(processName, "W3WP", StringComparison.OrdinalIgnoreCase);
	}

	internal static bool CurrentProcessIsTimerService()
	{
		string processName = ProcessName;
		return string.Equals(processName, "OWSTIMER", StringComparison.OrdinalIgnoreCase);
	}

	internal static void SetBypassUseRemoteApis(HttpContext context)
	{
		if (context != null)
		{
			context.Items["_spBypassUseRemoteApis"] = true;
		}
	}

	internal static bool GetBypassUseRemoteApis(HttpContext context)
	{
		if (context != null && context.Items["_spBypassUseRemoteApis"] != null)
		{
			return true;
		}
		return false;
	}

	internal static IdentityLoggingInfo GetCurrentIdentityLoggingInfo()
	{
		if (!CurrentProcessIsWebServer())
		{
			return ProcessIdentityLoggingInfo;
		}
		return SPUtility.GetCurrentThreadUserLoggingInfo();
	}

	internal static void GetCurrentAppPrincipal(out string name, out bool isHostHeaderAppPrincipal)
	{
		if (CurrentAppPrincipalToken == null)
		{
			name = null;
			isHostHeaderAppPrincipal = false;
		}
		else
		{
			name = CurrentAppPrincipalToken.Name;
			isHostHeaderAppPrincipal = CurrentAppPrincipalToken.IsHostHeaderAppPrincipal;
		}
	}

	internal static void SetCurrentAppPrincipalToken(SPAppPrincipalToken token)
	{
		SPThreadContext.Set("_SPAppPrincipalToken", token);
	}

	internal static IClaimsIdentity GetIncomingAppIdentity()
	{
		return SPThreadContext.Get("_SPAppPrincipalIdentity") as IClaimsIdentity;
	}

	internal static void SetIncomingAppIdentity(IClaimsIdentity appIdentity)
	{
		SPThreadContext.Set("_SPAppPrincipalIdentity", appIdentity);
	}

	internal static IDisposable CreateAppPrincipalTokenScope(SPAppPrincipalToken token)
	{
		return new SPAppPrincipalTokenScope(token, suppress: false);
	}

	public static IDisposable CreateAppPrincipalSuppressionScope()
	{
		return new SPAppPrincipalSuppressionScope();
	}
}
