using System;
using System.Collections.Generic;
using System.IdentityModel.Claims;
using System.IdentityModel.Selectors;
using System.IdentityModel.Tokens;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.ServiceModel.Description;
using System.ServiceModel.Security;
using System.Threading;
using System.Web;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.IdentityModel.Protocols.WSTrust;
using Microsoft.IdentityModel.S2S.Tokens;
using Microsoft.IdentityModel.Tokens;
using Microsoft.IdentityModel.WindowsTokenService;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.ApplicationServices;
using Microsoft.SharePoint.Authentication;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint;

[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class SPSecurityContext
{
	private const string CachedTokenKey = "WFE_CachedToken";

	private const string IsWindowsTokenCachedKey = "WFE_WindowsTokenCachedKey";

	private static readonly bool s_IsEvalMode = SPServer.LocalServerRole == SPServerRole.SingleServer;

	private static RSA s_RsaUseKeyAlgorithm;

	private static object s_RsaInitLock = new object();

	private static Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannelFactory s_StsChannelFactory;

	private static readonly object s_StsChannelFactoryLockObject = new object();

	private static Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannelFactory s_StsAsymmetricChannelFactory;

	private static readonly object s_StsAsymmetricChannelFactoryLockObject = new object();

	private static SecurityToken s_ProcessToken;

	private static object s_ProcessTokenSyncObject = new object();

	private static SPSecurityTokenCache s_ServiceSecurityTokenCache;

	private static readonly object s_ServiceSecurityTokenCacheLockObject = new object();

	private static bool s_ClaimsToWindowsTokenServiceEnabled;

	private static bool s_ClaimsToWindowsTokenServiceSatusChecked;

	private static readonly object s_UseEnhancedSignInFailureDetectionLockObject = new object();

	private static bool s_UseEnhancedSignInFailureDetectionValue;

	private static DateTime s_UseEnhancedSignInFailureDetectionLastTimeChecked = DateTime.MinValue;

	private static TimeSpan s_UseEnhancedSignInFailureDetectionRefreshWindow = new TimeSpan(0, 2, 0);

	[ThreadStatic]
	private static bool s_ContextCacheHandleInProgress;

	private static bool ClaimsToWindowsTokenServiceEnabled
	{
		get
		{
			bool result = true;
			if (s_ClaimsToWindowsTokenServiceSatusChecked)
			{
				result = s_ClaimsToWindowsTokenServiceEnabled;
			}
			return result;
		}
		set
		{
			bool flag = s_ClaimsToWindowsTokenServiceSatusChecked;
			bool flag2 = s_ClaimsToWindowsTokenServiceEnabled;
			s_ClaimsToWindowsTokenServiceSatusChecked = true;
			s_ClaimsToWindowsTokenServiceEnabled = value;
			if (!value && (!flag || flag2))
			{
				ULS.SendTraceTag(1591139u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Claims to Windows Service is not started. Do not start unless truly needed.");
			}
		}
	}

	internal static bool UseEnhancedSignInFailureDetection
	{
		get
		{
			bool result = false;
			try
			{
				if (!(DateTime.UtcNow - s_UseEnhancedSignInFailureDetectionLastTimeChecked < s_UseEnhancedSignInFailureDetectionRefreshWindow))
				{
					lock (s_UseEnhancedSignInFailureDetectionLockObject)
					{
						if (DateTime.UtcNow - s_UseEnhancedSignInFailureDetectionLastTimeChecked < s_UseEnhancedSignInFailureDetectionRefreshWindow)
						{
							result = s_UseEnhancedSignInFailureDetectionValue;
						}
						else
						{
							s_UseEnhancedSignInFailureDetectionValue = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedSecurityTokenServiceSignInCallFailureDetection);
							s_UseEnhancedSignInFailureDetectionLastTimeChecked = DateTime.UtcNow;
							ULS.SendTraceTag(6889796u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Got fresh value for UseEnhancedSecurityTokenServiceSignInCallFailureDetection flight. Value: '{0}', Time: '{1}'.", s_UseEnhancedSignInFailureDetectionValue, s_UseEnhancedSignInFailureDetectionLastTimeChecked);
							result = s_UseEnhancedSignInFailureDetectionValue;
						}
					}
				}
				else
				{
					result = s_UseEnhancedSignInFailureDetectionValue;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6889797u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Exception calculating update on feature UseEnhancedSignInFailureDetection. Exception: '{0}'.", ex);
				result = false;
			}
			return result;
		}
	}

	private static SPSecurityTokenCache ServiceSecurityTokenCache
	{
		get
		{
			if (s_ServiceSecurityTokenCache == null)
			{
				lock (s_ServiceSecurityTokenCacheLockObject)
				{
					if (s_ServiceSecurityTokenCache == null)
					{
						SPSecurityTokenServiceManager localOrThrow = SPSecurityTokenServiceManager.LocalOrThrow;
						SPSecurityTokenCache sPSecurityTokenCache = new SPSecurityTokenCache("Service", localOrThrow.MaxServiceTokenCacheItems, localOrThrow.MaxServiceTokenOptimisticCacheItems, localOrThrow.ServiceTokenCacheExpirationWindow, SPSecurityTokenCacheOptions.EnableHttpContextCache);
						Thread.MemoryBarrier();
						s_ServiceSecurityTokenCache = sPSecurityTokenCache;
					}
				}
			}
			return s_ServiceSecurityTokenCache;
		}
	}

	public static bool IsWindowsIdentityAvailable
	{
		get
		{
			bool result = false;
			if (!(Thread.CurrentPrincipal.Identity is IClaimsIdentity { IsAuthenticated: not false } claimsIdentity))
			{
				return false;
			}
			foreach (Microsoft.IdentityModel.Claims.Claim claim in claimsIdentity.Claims)
			{
				if (SPClaimTypes.Equals(SPClaimTypes.IdentityProvider, claim.ClaimType))
				{
					result = SPClaim.EqualClaimValues(claim.Value, SPIdentityProviderTypes.Windows);
					break;
				}
			}
			return result;
		}
	}

	private static SecurityToken SecurityTokenFromContext()
	{
		SecurityToken result = null;
		if (SPSecurity.ImpersonatingSelf)
		{
			return null;
		}
		IClaimsIdentity claimsIdentityFromContext = GetClaimsIdentityFromContext();
		if (claimsIdentityFromContext != null)
		{
			result = claimsIdentityFromContext.BootstrapToken;
		}
		return result;
	}

	private static Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannel GetTrustChannel()
	{
		Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannel wSTrustChannel = null;
		if (ShouldRefreshChannelFactory(s_StsChannelFactory))
		{
			lock (s_StsChannelFactoryLockObject)
			{
				if (ShouldRefreshChannelFactory(s_StsChannelFactory))
				{
					Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannelFactory wSTrustChannelFactory = new Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannelFactory(SPSecurityTokenServiceApplication.Binding, SPSecurityTokenServiceApplication.EndpointAddress);
					wSTrustChannelFactory.TrustVersion = TrustVersion.WSTrust13;
					wSTrustChannelFactory.SecurityTokenHandlerCollectionManager[""].AddOrReplace(new JsonWebSecurityTokenHandler());
					ULS.SendTraceTag(832277u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPSecurityContext: Added JsonWebSecurityTokenHandler to trust channel factory");
					wSTrustChannelFactory.SecurityTokenHandlerCollectionManager[""].AddOrReplace(new SPIdentityProofTokenHandler());
					ULS.SendTraceTag(3536854u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPSecurityContext: Added SPIdentityAndProofTokenHandler to trust channel factory");
					wSTrustChannelFactory.WSTrustRequestSerializer = new SPTrust13RequestSerializer();
					ULS.SendTraceTag(832278u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPSecurityContext: Replaced WSTrustRequestSerializer with SPTrust13RequestSerializer");
					SPSecurityTokenServiceBehavior.Attach(wSTrustChannelFactory);
					ULS.SendTraceTag(1050079u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPSecurityContext: The SecurityTokenServiceBehavior is attached to the TrustChannel.");
					s_StsChannelFactory = wSTrustChannelFactory;
				}
			}
		}
		return s_StsChannelFactory.CreateChannel() as Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannel;
	}

	private static Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannel GetAsymmetricTrustChannel()
	{
		Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannel wSTrustChannel = null;
		if (ShouldRefreshChannelFactory(s_StsAsymmetricChannelFactory))
		{
			lock (s_StsAsymmetricChannelFactoryLockObject)
			{
				if (ShouldRefreshChannelFactory(s_StsAsymmetricChannelFactory))
				{
					Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannelFactory wSTrustChannelFactory = new Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannelFactory(SPSecurityTokenServiceApplication.ActAsBinding, SPSecurityTokenServiceApplication.ActAsEndpointAddress);
					RSA rsaUseKeyAlgorithm = GetRsaUseKeyAlgorithm();
					RsaSecurityToken rsaSecurityToken = new RsaSecurityToken(rsaUseKeyAlgorithm);
					SPRsaFederatedClientCredentials sPRsaFederatedClientCredentials = new SPRsaFederatedClientCredentials(rsaSecurityToken);
					wSTrustChannelFactory.Endpoint.Behaviors.Remove(typeof(ClientCredentials));
					wSTrustChannelFactory.Endpoint.Behaviors.Add(sPRsaFederatedClientCredentials);
					if (sPRsaFederatedClientCredentials.ClientCertificate != null && sPRsaFederatedClientCredentials.ClientCertificate.Certificate != null)
					{
						List<SecurityToken> list = new List<SecurityToken>();
						list.Add(new X509SecurityToken(sPRsaFederatedClientCredentials.ClientCertificate.Certificate));
						wSTrustChannelFactory.SecurityTokenResolver = SecurityTokenResolver.CreateDefaultSecurityTokenResolver(list.AsReadOnly(), canMatchLocalId: false);
					}
					SPSecurityTokenServiceBehavior.Attach(wSTrustChannelFactory);
					ULS.SendTraceTag(1050080u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPSecurityContext: The SecurityTokenServiceBehavior is attached to the AsymmetricTrustChannel.");
					s_StsAsymmetricChannelFactory = wSTrustChannelFactory;
				}
			}
		}
		return s_StsAsymmetricChannelFactory.CreateChannel() as Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannel;
	}

	private static bool ShouldRefreshChannelFactory(Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannelFactory channelFactory)
	{
		bool result = false;
		if (channelFactory == null)
		{
			result = true;
		}
		else if (CommunicationState.Closed == channelFactory.State || CommunicationState.Faulted == channelFactory.State)
		{
			result = true;
		}
		return result;
	}

	private static SecurityToken SecurityTokenForContext(Uri context, bool bearerToken, SecurityToken onBehalfOf, SecurityToken actAs, SecurityToken delegateTo, SPRequestSecurityTokenProperties properties = null)
	{
		SecurityToken result = null;
		SPRequestSecurityToken sPRequestSecurityToken = new SPRequestSecurityToken(SPSecurityTokenServiceApplication.RequestTypeIssue);
		sPRequestSecurityToken.AppliesTo = new EndpointAddress(context);
		if (bearerToken)
		{
			sPRequestSecurityToken.KeyType = "http://docs.oasis-open.org/ws-sx/ws-trust/200512/Bearer";
		}
		else
		{
			sPRequestSecurityToken.KeyType = "http://docs.oasis-open.org/ws-sx/ws-trust/200512/PublicKey";
			RSA rsaUseKeyAlgorithm = GetRsaUseKeyAlgorithm();
			SecurityKeyIdentifier ski = new SecurityKeyIdentifier(new RsaKeyIdentifierClause(rsaUseKeyAlgorithm));
			RsaSecurityToken token = new RsaSecurityToken(rsaUseKeyAlgorithm);
			sPRequestSecurityToken.UseKey = new UseKey(ski, token);
		}
		if (onBehalfOf != null)
		{
			sPRequestSecurityToken.OnBehalfOf = new Microsoft.IdentityModel.Tokens.SecurityTokenElement(onBehalfOf);
		}
		if (actAs != null)
		{
			sPRequestSecurityToken.ActAs = new Microsoft.IdentityModel.Tokens.SecurityTokenElement(actAs);
		}
		if (delegateTo != null)
		{
			sPRequestSecurityToken.DelegateTo = new Microsoft.IdentityModel.Tokens.SecurityTokenElement(delegateTo);
		}
		RequestSecurityToken requestSecurityToken = null;
		if (properties != null && (requestSecurityToken = sPRequestSecurityToken) != null)
		{
			properties.CopyTo(requestSecurityToken.Properties);
		}
		Microsoft.IdentityModel.Protocols.WSTrust.WSTrustChannel wSTrustChannel = null;
		try
		{
			wSTrustChannel = ((!("http://docs.oasis-open.org/ws-sx/ws-trust/200512/PublicKey" == sPRequestSecurityToken.KeyType)) ? GetTrustChannel() : GetAsymmetricTrustChannel());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1718841654u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.High, "SPSecurityContext: Get trust client failed with exception: {0}", ex.ToString());
			ULSEvent.eventSharedServices_Claim_CantEstablishEndPointForContext.Send(ex.Message);
			throw;
		}
		try
		{
			result = wSTrustChannel.Issue(sPRequestSecurityToken);
			wSTrustChannel.Close();
		}
		catch (ThreadAbortException)
		{
		}
		catch (TimeoutException ex3)
		{
			string text = $"Security Token Service timed out [Correlation ID : {ULS.CorrelationGetVisibleID()} ] with exception: {ex3.ToString()}";
			ULS.SendMappedEventTag(6140577u, ULSEvent.eventAuthentication_SecurityTokenServiceTimedOut, text);
			throw;
		}
		catch (Exception ex4)
		{
			if (UseEnhancedSignInFailureDetection && SPSecurityTokenServiceFailureUtilities.IsTokenIssuanceFailureExceptionInNameSpace(ex4, "http://schemas.microsoft.com/sharepoint/2014/06/signin/failure"))
			{
				ULS.SendTraceTag(6889798u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "SPSecurityContext: Request for security token failed with sign-in exception. Exception: {0}", ex4.ToString());
			}
			else
			{
				ULS.SendTraceTag(1718841655u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.High, "SPSecurityContext: Request for security token failed with exception: {0}", ex4.ToString());
				ULSEvent.eventSharedServices_Claim_CantIssueSecurityToken.Send(ex4.Message);
			}
			throw;
		}
		finally
		{
			if (wSTrustChannel.State != CommunicationState.Closed)
			{
				wSTrustChannel.Abort();
			}
		}
		return result;
	}

	internal static IClaimsIdentity GetClaimsIdentityFromContext()
	{
		IClaimsIdentity result = null;
		if (!(Thread.CurrentPrincipal is IClaimsPrincipal claimsPrincipal))
		{
			if (((Thread.CurrentPrincipal != null) ? Thread.CurrentPrincipal.Identity : null) is IClaimsIdentity claimsIdentity)
			{
				result = claimsIdentity;
			}
		}
		else if (0 >= claimsPrincipal.Identities.Count)
		{
			ULS.SendTraceTag(1652109937u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPSecurityContext: Identity missing.");
		}
		else if (1 < claimsPrincipal.Identities.Count)
		{
			ULS.SendTraceTag(1652109938u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPSecurityContext: Too many identities.");
			result = claimsPrincipal.Identities[0];
		}
		else
		{
			result = claimsPrincipal.Identities[0];
		}
		return result;
	}

	[Obsolete("Please FormatFormsUserNameSecurityTokenID(String membershipProviderName, String roleProviderName, bool isPersisted) instead.", false)]
	internal static string FormatFormsUserNameSecurityTokenID(string membershipProviderName, string roleProviderName)
	{
		string text = null;
		bool isPersisted = true;
		if (SPSecurityTokenServiceManager.Local.UseSessionCookies)
		{
			isPersisted = false;
		}
		return FormatFormsUserNameSecurityTokenID(membershipProviderName, roleProviderName, isPersisted);
	}

	internal static string FormatFormsUserNameSecurityTokenID(string membershipProviderName, string roleProviderName, bool isPersisted)
	{
		bool flag = !string.IsNullOrEmpty(roleProviderName);
		if (string.IsNullOrEmpty(membershipProviderName))
		{
			throw new ArgumentNullException("membershipProviderName");
		}
		if (membershipProviderName.Contains(":"))
		{
			throw new ArgumentException(null, membershipProviderName);
		}
		if (flag && roleProviderName.Contains(":"))
		{
			throw new ArgumentException(null, "roleProviderName");
		}
		string text = null;
		if (flag)
		{
			return membershipProviderName + ":" + roleProviderName + ":" + (isPersisted ? bool.TrueString : bool.FalseString);
		}
		return membershipProviderName + "::" + (isPersisted ? bool.TrueString : bool.FalseString);
	}

	[Obsolete("Please CreateFormsUserNameSecurityToken(String membershipProviderName, String roleProviderName, String username, String password, bool isPersisted) instead.", false)]
	internal static UserNameSecurityToken CreateFormsUserNameSecurityToken(string membershipProviderName, string roleProviderName, string username, string password)
	{
		UserNameSecurityToken userNameSecurityToken = null;
		bool isPersisted = true;
		if (SPSecurityTokenServiceManager.Local.UseSessionCookies)
		{
			isPersisted = false;
		}
		return CreateFormsUserNameSecurityToken(membershipProviderName, roleProviderName, username, password, isPersisted);
	}

	internal static UserNameSecurityToken CreateFormsUserNameSecurityToken(string membershipProviderName, string roleProviderName, string username, string password, bool isPersisted)
	{
		if (string.IsNullOrEmpty(membershipProviderName))
		{
			throw new ArgumentNullException("membershipProviderName");
		}
		if (string.IsNullOrEmpty(username))
		{
			throw new ArgumentNullException("username");
		}
		if (password == null)
		{
			throw new ArgumentNullException("password");
		}
		return new UserNameSecurityToken(username, password, FormatFormsUserNameSecurityTokenID(membershipProviderName, roleProviderName, isPersisted));
	}

	private static RSA GetRsaUseKeyAlgorithm()
	{
		if (s_RsaUseKeyAlgorithm == null)
		{
			lock (s_RsaInitLock)
			{
				if (s_RsaUseKeyAlgorithm == null)
				{
					try
					{
						using (SecurityContext.RevertToSelf())
						{
							CspParameters cspParameters = new CspParameters();
							cspParameters.Flags = CspProviderFlags.UseMachineKeyStore | CspProviderFlags.NoPrompt;
							cspParameters.KeyContainerName = "CLR{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
							s_RsaUseKeyAlgorithm = new RSACryptoServiceProvider(cspParameters);
						}
					}
					catch
					{
						throw;
					}
				}
			}
		}
		return s_RsaUseKeyAlgorithm;
	}

	internal static Uri GetSafeAppliesToFromHttpContext()
	{
		Uri uri = null;
		Uri webApplicationUriForHttpContext = SPClaimProviderManager.GetWebApplicationUriForHttpContext();
		if (null == webApplicationUriForHttpContext)
		{
			throw new InvalidOperationException();
		}
		Uri url = HttpContext.Current.Request.Url;
		Uri uri2 = new Uri(url.GetLeftPart(UriPartial.Authority));
		if (!webApplicationUriForHttpContext.Equals(uri2))
		{
			Uri relativeUri = uri2.MakeRelativeUri(url);
			return new Uri(webApplicationUriForHttpContext, relativeUri);
		}
		return url;
	}

	internal static SecurityToken SecurityTokenForOnBehalfOfContext(Uri context, SecurityToken onBehalfOf)
	{
		return SecurityTokenForContext(context, bearerToken: true, onBehalfOf, null, null);
	}

	internal static SecurityToken SecurityTokenForNativeApplicationAuthentication(Uri context, SecurityToken onBehalfOf, SPFormsAuthenticationOption cookieOptions, bool canStoreTokenReference = false)
	{
		if (null == context)
		{
			throw new ArgumentNullException("context");
		}
		if (onBehalfOf == null)
		{
			throw new ArgumentNullException("onBehalfOf");
		}
		SPRequestSecurityTokenProperties sPRequestSecurityTokenProperties = new SPRequestSecurityTokenProperties();
		sPRequestSecurityTokenProperties.CanStoreTokenReference = canStoreTokenReference;
		sPRequestSecurityTokenProperties.FormsAuthenticationOptions = (int)cookieOptions;
		sPRequestSecurityTokenProperties.IsOAuthRequest = true;
		return SecurityTokenForContext(context, bearerToken: true, onBehalfOf, null, null, sPRequestSecurityTokenProperties);
	}

	internal static SecurityToken SecurityTokenForApplicationAuthentication(Uri context, SecurityToken onBehalfOf, bool canStoreTokenReference = false)
	{
		if (null == context)
		{
			throw new ArgumentNullException("context");
		}
		if (onBehalfOf == null)
		{
			throw new ArgumentNullException("onBehalfOf");
		}
		SPRequestSecurityTokenProperties sPRequestSecurityTokenProperties = new SPRequestSecurityTokenProperties();
		sPRequestSecurityTokenProperties.CanStoreTokenReference = canStoreTokenReference;
		sPRequestSecurityTokenProperties.IsOAuthRequest = true;
		return SecurityTokenForContext(context, bearerToken: true, onBehalfOf, null, null, sPRequestSecurityTokenProperties);
	}

	public static SecurityToken SecurityTokenForProofTokenAuthentication(SecurityToken identityToken, SecurityToken proofToken)
	{
		if (identityToken == null)
		{
			throw new ArgumentNullException("identityToken");
		}
		if (proofToken == null)
		{
			throw new ArgumentNullException("proofToken");
		}
		Uri contextUri = SPAlternateUrl.ContextUri;
		SPRequestSecurityTokenProperties sPRequestSecurityTokenProperties = new SPRequestSecurityTokenProperties();
		sPRequestSecurityTokenProperties.CanStoreTokenReference = true;
		sPRequestSecurityTokenProperties.IsOAuthRequest = true;
		return SecurityTokenForContext(contextUri, bearerToken: true, new SPIdentityProofToken(identityToken, proofToken), null, null, sPRequestSecurityTokenProperties);
	}

	internal static SPApplicationContextAccessToken SecurityTokenForApplicationContext(SPIdentityContext userIdentityContext, string applicationId, Uri applicationRealm, SPApplicationContextAccessTokenType applicationTokenType, SPApplicationDelegationConsentType consentValue)
	{
		if (userIdentityContext == null)
		{
			throw new ArgumentNullException("userIdentityContext");
		}
		if (applicationId == null)
		{
			throw new ArgumentNullException("applicationId");
		}
		if (string.IsNullOrWhiteSpace(applicationId))
		{
			throw new ArgumentException(null, "applicationId");
		}
		if (null == applicationRealm)
		{
			throw new ArgumentNullException("applicationRealm");
		}
		if (null == SPServiceContext.Current)
		{
			throw new InvalidOperationException("This api has to run in a service context");
		}
		if (!SPSecurityTokenServiceManager.LocalOrThrow.AllowOAuthOverHttp && !Uri.UriSchemeHttps.Equals(applicationRealm.Scheme, StringComparison.OrdinalIgnoreCase))
		{
			throw new SPException(SPResource.GetString("RequestRequiresSSL", applicationRealm.ToString()));
		}
		SPOAuthPerformanceCounterSet.MarketplaceOutgoingTokensHitCount.Increment();
		SPOAuthPerformanceCounterSet.MarketplaceOutgoingTokensRPS.Increment();
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("SecurityTokenForApplicationContext()", SPMonitoredScopeThreshold.Local.MarketplaceOutgoingAllOverheadThreshold);
		string realm = SPSecurityTokenServiceDiscoveryManager.AuthenticationRealmForContext(SPServiceContext.Current);
		OAuth2EndpointIdentity oAuth2EndpointIdentity = OAuth2EndpointIdentity.Create(realm, applicationId, applicationRealm);
		SPApplicationContext applicationContext = new SPApplicationContext(SPServiceContext.Current, userIdentityContext, oAuth2EndpointIdentity);
		SPApplicationContextAccessToken result = SPApplicationContextAccessToken.IssueApplicationContextAccessToken(SPServiceContext.Current, new SPApplicationContextAccessTokenCreationParameters(userIdentityContext, oAuth2EndpointIdentity, applicationContext, applicationTokenType, consentValue));
		if (sPMonitoredScope.m_ExecutionTime.ElapsedTime > TimeSpan.FromMilliseconds(SPMonitoredScopeThreshold.Local.MarketplaceOutgoingThreshold))
		{
			SPOAuthPerformanceCounterSet.MarketplaceOutgoingTokensExceedingHitCount.Increment();
		}
		SPOAuthPerformanceCounterSet.MarketplaceOutgoingTokensAverageLatency.Increment((long)sPMonitoredScope.m_ExecutionTime.ElapsedTime.TotalMilliseconds);
		return result;
	}

	internal static SecurityToken SecurityTokenForServiceContext(Uri contextUri)
	{
		SecurityToken serviceToken;
		using (new SPMonitoredScope("GetServiceSecurityToken"))
		{
			SPSecurityTokenCache serviceSecurityTokenCache = ServiceSecurityTokenCache;
			string text = null;
			SecurityToken userToken = SecurityTokenFromContext();
			if (userToken != null)
			{
				text = userToken.Id;
				if (serviceSecurityTokenCache.TryGetValue(text, out serviceToken))
				{
					return serviceToken;
				}
				SecurityContext.RunAsProcess(delegate
				{
					serviceToken = SecurityTokenForContext(contextUri, bearerToken: false, null, userToken, null);
				});
			}
			else
			{
				WindowsIdentity current = WindowsIdentity.GetCurrent();
				if (current != null)
				{
					IClaimsIdentity claimsIdentityFromContext = GetClaimsIdentityFromContext();
					if (claimsIdentityFromContext != null && !claimsIdentityFromContext.IsAuthenticated && !SPSecurity.ImpersonatingSelf && ((!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenAnonymousUsesSid) && !string.Equals(current.Name, SPSecurityTokenServiceManager.AnonymousUserName, StringComparison.OrdinalIgnoreCase)) || (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenAnonymousUsesSid) && !object.Equals(current.User, SPSecurityTokenServiceManager.AnonymousSecurityIdentifier))))
					{
						string text2 = (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenAnonymousUsesSid) ? current.User.ToString() : current.Name);
						ULS.SendTraceTag(17085911u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "The request has been determined to be anonymous but the WindowsIdentity does not match the anonymous user. Id:'{0}'", text2);
						throw new InvalidOperationException(SPResource.GetString("SecurityTokenRequestCannotBeCompleted"));
					}
					if (s_IsEvalMode)
					{
						CacheHandleIfNeeded(current);
					}
					SecurityIdentifier user = current.User;
					if (null != user)
					{
						text = user.ToString();
						if (serviceSecurityTokenCache.TryGetValue(text, out serviceToken))
						{
							return serviceToken;
						}
					}
				}
				SecurityToken processSecurityTokenForServiceContext = GetProcessSecurityTokenForServiceContext();
				serviceToken = SecurityTokenForContext(contextUri, bearerToken: false, null, null, processSecurityTokenForServiceContext);
			}
			if (text != null)
			{
				serviceSecurityTokenCache.Add(text, serviceToken);
			}
		}
		return serviceToken;
	}

	internal static SecurityToken SecurityTokenForLegacyLoginContext(Uri context)
	{
		return SecurityTokenForContext(context, bearerToken: true, null, null, null);
	}

	private static void CacheHandleIfNeeded(WindowsIdentity windowsIdentity)
	{
		if (!s_ContextCacheHandleInProgress)
		{
			s_ContextCacheHandleInProgress = true;
			SPWindowsTokenCacheServiceProxy.CacheHandleIfNeeded(windowsIdentity);
			Thread.MemoryBarrier();
			s_ContextCacheHandleInProgress = false;
		}
	}

	internal static SecurityToken SecurityTokenForLegacyLogin()
	{
		SecurityToken securityToken = null;
		HttpContext httpContext = null;
		WindowsIdentity current = WindowsIdentity.GetCurrent();
		string name = current.Name;
		if ((httpContext = HttpContext.Current) == null)
		{
			if (OperationContext.Current == null)
			{
				CacheHandleIfNeeded(current);
			}
		}
		else if (httpContext.Request != null && (httpContext.Items["WFE_CachedToken" + name] == null || (securityToken = httpContext.Items["WFE_CachedToken" + name] as SecurityToken) == null))
		{
			Uri safeAppliesToFromHttpContext = GetSafeAppliesToFromHttpContext();
			securityToken = SecurityTokenForContext(safeAppliesToFromHttpContext, bearerToken: true, null, null, null);
			if (securityToken != null)
			{
				httpContext.Items["WFE_CachedToken" + name] = securityToken;
			}
			CacheHandleIfNeeded(current);
		}
		return securityToken;
	}

	internal static SecurityToken SecurityToken()
	{
		SecurityToken securityToken = SecurityTokenFromContext();
		if (securityToken == null)
		{
			securityToken = SecurityTokenForLegacyLogin();
		}
		return securityToken;
	}

	internal static SecurityToken GetSecurityToken(GenericXmlSecurityToken token)
	{
		if (token == null)
		{
			throw new ArgumentNullException("token");
		}
		SecurityToken securityToken = null;
		Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection securityTokenHandlerCollection = Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection.CreateDefaultSecurityTokenHandlerCollection();
		using XmlNodeReader reader = new XmlNodeReader(token.TokenXml);
		return securityTokenHandlerCollection.ReadToken(reader);
	}

	internal static SecurityToken GetProcessSecurityTokenForServiceContext()
	{
		if (!IsValidSecurityToken(s_ProcessToken))
		{
			using (new SPMonitoredScope("GetProcessSecurityTokenForServiceContext"))
			{
				lock (s_ProcessTokenSyncObject)
				{
					if (!IsValidSecurityToken(s_ProcessToken))
					{
						Uri contextUri = new Uri("urn:schemas-microsoft-com:sharepoint:service");
						SecurityContext.RunAsProcess(delegate
						{
							s_ProcessToken = SecurityTokenForContext(contextUri, bearerToken: false, null, null, null);
						});
					}
				}
			}
		}
		return s_ProcessToken;
	}

	private static bool IsValidSecurityToken(SecurityToken token)
	{
		if (token == null)
		{
			return false;
		}
		SPSecurityTokenServiceManager localOrThrow = SPSecurityTokenServiceManager.LocalOrThrow;
		long num = token.ValidTo.Ticks - DateTime.UtcNow.Ticks;
		if (num < localOrThrow.ServiceTokenCacheExpirationWindow.Ticks)
		{
			return false;
		}
		return true;
	}

	internal static IClaimsIdentity GetClaimsIdentityFromSecurityToken(SecurityToken securityToken)
	{
		IClaimsIdentity claimsIdentity = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection tokenHandlerCollection = null;
			Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollectionManager collectionManager = Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollectionManager.CreateDefaultSecurityTokenHandlerCollectionManager();
			SPSecurityTokenServiceManager.ConfigureTokenHandlerCollection(SPSecurityTokenServiceManager.Local, collectionManager, "", out tokenHandlerCollection);
			if (securityToken is GenericXmlSecurityToken genericXmlSecurityToken)
			{
				using XmlNodeReader reader = new XmlNodeReader(genericXmlSecurityToken.TokenXml);
				securityToken = tokenHandlerCollection.ReadToken(reader);
			}
			claimsIdentity = tokenHandlerCollection.ValidateToken(securityToken)[0];
		});
		return claimsIdentity;
	}

	public static WindowsIdentity GetWindowsIdentity()
	{
		if (!(Thread.CurrentPrincipal.Identity is IClaimsIdentity { IsAuthenticated: not false } claimsIdentity))
		{
			throw new InvalidOperationException();
		}
		string text = null;
		string text2 = null;
		string value = null;
		string claimValueOne = null;
		string text3 = null;
		foreach (Microsoft.IdentityModel.Claims.Claim claim in claimsIdentity.Claims)
		{
			if (SPClaimTypes.Equals(System.IdentityModel.Claims.ClaimTypes.Upn, claim.ClaimType))
			{
				text = claim.Value;
			}
			else if (SPClaimTypes.Equals(SPClaimTypes.UserLogonName, claim.ClaimType))
			{
				text2 = claim.Value;
			}
			else if (SPClaimTypes.Equals(SPClaimTypes.UserIdentifier, claim.ClaimType))
			{
				value = claim.Value;
			}
			else if (SPClaimTypes.Equals(SPClaimTypes.IdentityProvider, claim.ClaimType))
			{
				claimValueOne = claim.Value;
			}
			else if (SPClaimTypes.Equals("http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid", claim.ClaimType))
			{
				text3 = claim.Value;
			}
		}
		if (!SPClaim.EqualClaimValues(claimValueOne, SPIdentityProviderTypes.Windows))
		{
			return null;
		}
		if (string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(value))
		{
			SPClaim sPClaim = SPClaimEncodingManager.DecodeClaim(value);
			text2 = sPClaim.Value;
		}
		try
		{
			if (SPServer.LocalServerRole == SPServerRole.SingleServer)
			{
				SPWindowsTokenCacheServiceProxy local = SPWindowsTokenCacheServiceProxy.Local;
				IntPtr userHandle = local.GetUserHandle(SPKernel32.GetCurrentProcessId());
				WindowsIdentity windowsIdentity = null;
				return (!(IntPtr.Zero == userHandle)) ? new WindowsIdentity(userHandle) : null;
			}
			if (string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2))
			{
				int num = text2.IndexOf('\\');
				if (num > 0)
				{
					text = text2.Substring(num + 1) + "@" + text2.Substring(0, num);
				}
			}
			WindowsIdentity windowsIdentity2 = null;
			if (ClaimsToWindowsTokenServiceEnabled)
			{
				windowsIdentity2 = S4UClient.UpnLogon(text);
				string value2 = windowsIdentity2.User.Value;
				if (!string.Equals(text3, value2, StringComparison.OrdinalIgnoreCase))
				{
					windowsIdentity2.Dispose();
					ULS.SendTraceTag(1731749687u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "SPSecurityContext: Windows identity obtained from UPN '{0}' contains SID '{1}' which does not match current user '{2}' SID '{3}' so we are rejecting the windowsidentity.", text, value2, text2 ?? string.Empty, text3 ?? string.Empty);
					throw new ArgumentOutOfRangeException("upn");
				}
			}
			return windowsIdentity2;
		}
		catch (Exception ex)
		{
			if (SPServer.LocalServerRole == SPServerRole.SingleServer)
			{
				ULS.SendTraceTag(1719040056u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "SPSecurityContext: Could not retrieve a valid windows identity for username '{0}' from the windows token cache service. Exception: '{1}'.", text2, ex);
			}
			else
			{
				if (ex is EndpointNotFoundException)
				{
					ClaimsToWindowsTokenServiceEnabled = false;
				}
				ULS.SendTraceTag(1652176748u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "SPSecurityContext: Could not retrieve a valid windows identity for username '{0}' with UPN '{1}'. UPN is required when Kerberos constrained delegation is used. Exception: {2}.", text2, text, ex);
			}
			throw new InvalidOperationException(SPResource.GetString("CouldNotLoadWindowsIdentity"), ex);
		}
	}

	[Obsolete("Please SecurityTokenForFormsAuthentication(Uri context, String membershipProviderName, String roleProviderName, String username, String password, SPFormsAuthenticationOption options) instead.", false)]
	public static SecurityToken SecurityTokenForFormsAuthentication(Uri context, string membershipProviderName, string roleProviderName, string username, string password)
	{
		SecurityToken securityToken = null;
		SPFormsAuthenticationOption sPFormsAuthenticationOption = SPFormsAuthenticationOption.None;
		if (!SPSecurityTokenServiceManager.Local.UseSessionCookies)
		{
			sPFormsAuthenticationOption |= SPFormsAuthenticationOption.PersistentSignInRequest;
		}
		return SecurityTokenForFormsAuthentication(context, membershipProviderName, roleProviderName, username, password, sPFormsAuthenticationOption);
	}

	public static SecurityToken SecurityTokenForFormsAuthentication(Uri context, string membershipProviderName, string roleProviderName, string username, string password, SPFormsAuthenticationOption options)
	{
		SecurityToken result = null;
		bool isPersisted = false;
		if ((options & SPFormsAuthenticationOption.PersistentSignInRequest) == SPFormsAuthenticationOption.PersistentSignInRequest)
		{
			isPersisted = true;
		}
		SecurityToken onBehalfOf = CreateFormsUserNameSecurityToken(membershipProviderName, roleProviderName, username, password, isPersisted);
		using (SecurityContext.RevertToSelf())
		{
			try
			{
				SPRequestSecurityTokenProperties properties = new SPRequestSecurityTokenProperties(SPRequestSecurityTokenPropertiesConstants.FormsAuthenticationOptions, (int)options);
				result = SecurityTokenForContext(context, bearerToken: true, onBehalfOf, null, null, properties);
			}
			catch (FaultException ex)
			{
				if (ex.Code == null || !("FailedToValidateUserNamePassword" == ex.Code.Name))
				{
					throw;
				}
				result = null;
			}
		}
		return result;
	}

	public static SecurityToken SecurityTokenForContext(Uri context)
	{
		if (null == context)
		{
			throw new ArgumentNullException("context");
		}
		return SecurityTokenForContext(context, bearerToken: false, null, null, null);
	}
}
