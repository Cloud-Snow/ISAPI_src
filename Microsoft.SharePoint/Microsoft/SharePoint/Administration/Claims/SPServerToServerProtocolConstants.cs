namespace Microsoft.SharePoint.Administration.Claims;

internal static class SPServerToServerProtocolConstants
{
	public const string NameIdentifierClaimType = "nameid";

	public const string IdentityProviderClaimType = "identityprovider";

	public const string TrustedForDelegationClaimType = "trustedfordelegation";

	public const string TrustedForImpersonationClaimType = "trustedfordelegation";

	public const string NameIdentifierIssuerClaimType = "nii";

	public const string ApplicationContextClaimType = "appctx";

	public const string ActorClaimType = "actor";

	public const string IsLoopbackTokenClaimType = "isloopback";

	public const string IsGuestUserClaimType = "isguestuser";

	public const string GuestUserTokenClaimType = "guestusertoken";

	public const string IsUserIdentityClaimType = "isuser";

	public const string CacheKeyClaimType = "cachekey";

	public const string SmtpClaimType = "smtp";

	public const string SipClaimType = "sip";

	public const string UpnClaimType = "upn";

	public const string ScopeClaimType = "scope";

	public const string ProofTokenClaimType = "prf";

	public const string PuidClaimType = "puid";

	public const string PersistentCookieOptionClaimType = "usePersistentCookie";

	public const string AnonymousNameIdentifierValue = "@";

	public const string TrueClaimValue = "true";

	public const string InternalIdentityProviderName = "ms.sp.int";

	public const string ExternalIdentityProviderName = "ms.sp.ext";

	public const string NativeIdentityProviderName = "ms.sp.ntv";

	public const string ClientRequestIdHeaderName = "client-request-id";

	public const string RequestIdHeaderName = "request-id";

	public const string ReturnClientRequestIdHeaderName = "return-client-request-id";

	public const string MSDiagnosticsHeaderName = "x-ms-diagnostics";

	public const int NativeAppIdAccredationValue = 0;

	public const int CertBasedTokenAppIdAccredationValue = 2;

	public const string AppIdClaimType = "appid";

	public const string AppIdAcrClaimType = "appidacr";

	public const string AuthTimeClaimType = "auth_time";

	public const string NativeFlowScopeClaimType = "scp";

	public const string AppOnlyPermissionsClaimType = "roles";

	public const string TenantIdClaimType = "tid";

	public const string UserImpersonationScopeValue = "user_impersonation";

	public const string FilesReadSelectedScopeValue = "Files.Read.Selected";

	public const string FilesReadWriteSelectedScopeValue = "Files.ReadWrite.Selected";

	public const string VersionClaimType = "ver";

	public const string EvoStsVersionClaimValue = "1.0";

	public static string ActorClaimAppIdSeparator = "@";

	public static string RequiresAuthenticationTokenClaimType = "requiresAuthenticationToken";

	public static readonly string[] WellKnwonAppsTrustedForDelegation = new string[2] { "00000003-0000-0000-c000-000000000000", "9e4a5442-a5c9-4f6f-b03f-5b9fcaaf24b1" };

	public static string InternalNameIdClaimType => SPClaimTypes.NameId;

	public static string InternalNameIdentifierIssuerClaimType => SPClaimTypes.NameIdIssuer;

	public static string InternalUserPrincipalNameClaimType => SPClaimTypes.UserPrincipalName;

	public static string InternalSMTPClaimType => SPClaimTypes.SMTP;

	public static string InternalSIPClaimType => SPClaimTypes.SIP;
}
