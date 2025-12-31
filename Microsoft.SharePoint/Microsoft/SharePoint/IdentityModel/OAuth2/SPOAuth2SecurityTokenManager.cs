using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IdentityModel.Tokens;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.IdentityModel.S2S.Protocols.OAuth2;
using Microsoft.IdentityModel.S2S.Tokens;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.IdentityServices;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.IdentityModel.OAuth2;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class SPOAuth2SecurityTokenManager
{
	private sealed class SPOAuth2SecurityTokenCacheKey
	{
		private string _nameIdentifier;

		private SPOAuth2SecurityTokenType _tokenType;

		private OAuth2EndpointIdentity _endpointIdentity;

		internal SPOAuth2SecurityTokenCacheKey(string nameIdentifier, SPOAuth2SecurityTokenType tokenType, OAuth2EndpointIdentity endpointIdentity)
		{
			if (nameIdentifier == null)
			{
				throw new ArgumentNullException("nameIdentifier");
			}
			if (null == endpointIdentity)
			{
				throw new ArgumentNullException("endpointIdentity");
			}
			_nameIdentifier = string.Intern(nameIdentifier);
			_tokenType = tokenType;
			_endpointIdentity = endpointIdentity;
		}

		public override int GetHashCode()
		{
			return _nameIdentifier.GetHashCode() ^ _tokenType.GetHashCode() ^ _endpointIdentity.GetHashCode();
		}

		public override bool Equals(object obj)
		{
			if (obj == null)
			{
				return false;
			}
			SPOAuth2SecurityTokenCacheKey sPOAuth2SecurityTokenCacheKey = obj as SPOAuth2SecurityTokenCacheKey;
			if (sPOAuth2SecurityTokenCacheKey != null && _nameIdentifier == sPOAuth2SecurityTokenCacheKey._nameIdentifier && _tokenType == sPOAuth2SecurityTokenCacheKey._tokenType)
			{
				return _endpointIdentity == sPOAuth2SecurityTokenCacheKey._endpointIdentity;
			}
			return false;
		}

		public bool Equals(SPOAuth2SecurityTokenCacheKey other)
		{
			if (other != null && _nameIdentifier == other._nameIdentifier && _tokenType == other._tokenType)
			{
				return _endpointIdentity == other._endpointIdentity;
			}
			return false;
		}

		public static bool operator ==(SPOAuth2SecurityTokenCacheKey a, SPOAuth2SecurityTokenCacheKey b)
		{
			if (!object.ReferenceEquals(a, b))
			{
				if ((object)a != null && (object)b != null && a._nameIdentifier == b._nameIdentifier && a._tokenType == b._tokenType)
				{
					return a._endpointIdentity == b._endpointIdentity;
				}
				return false;
			}
			return true;
		}

		public static bool operator !=(SPOAuth2SecurityTokenCacheKey a, SPOAuth2SecurityTokenCacheKey b)
		{
			return !(a == b);
		}
	}

	private sealed class RawSecurityToken : SecurityToken
	{
		private string _rawToken;

		private DateTime _validFrom;

		private DateTime _validTo;

		private string _correlationId;

		public override string Id
		{
			get
			{
				throw new NotImplementedException();
			}
		}

		public override ReadOnlyCollection<SecurityKey> SecurityKeys
		{
			get
			{
				throw new NotImplementedException();
			}
		}

		public override DateTime ValidFrom => _validFrom;

		public override DateTime ValidTo => _validTo;

		public string Value => _rawToken;

		public string OriginalCorrelationId => _correlationId;

		public RawSecurityToken(string rawToken, DateTime validFrom, DateTime validTo)
		{
			_rawToken = rawToken;
			_validFrom = validFrom;
			_validTo = validTo;
			_correlationId = ULS.CorrelationGet().ToString("D");
		}
	}

	private static readonly SPWeakReferenceMruCache<SPOAuth2SecurityTokenCacheKey, RawSecurityToken> s_ActorTokenCache = InitializeActorTokenCache();

	private static TimeSpan ApplicationTokenCacheExpirationWindow => SPSecurityTokenServiceManager.LocalOrThrow.ApplicationTokenCacheExpirationWindow;

	private static SPWeakReferenceMruCache<SPOAuth2SecurityTokenCacheKey, RawSecurityToken> InitializeActorTokenCache()
	{
		return new SPWeakReferenceMruCache<SPOAuth2SecurityTokenCacheKey, RawSecurityToken>("OAuth2ActorTokenCache", SPSecurityTokenServiceManager.LocalOrThrow.MinApplicationTokenCacheItems, SPSecurityTokenServiceManager.LocalOrThrow.MaxApplicationTokenCacheItems);
	}

	private static string GetTokenIssuerNameForBackwardCompatibility(SPServiceContext serviceContext)
	{
		string text = SPSecurityTokenServiceDiscoveryManager.AuthenticationRealmForContext(serviceContext);
		SPSecurityTokenServiceManager localOrThrow = SPSecurityTokenServiceManager.LocalOrThrow;
		if (localOrThrow.PidEnabled)
		{
			if (text == null)
			{
				return "00000003-0000-0ff1-ce00-000000000000";
			}
			return "00000003-0000-0ff1-ce00-000000000000@" + text;
		}
		if (text == null)
		{
			return "microsoft.sharepoint";
		}
		return "microsoft.sharepoint@" + text;
	}

	internal static string IssueBearerTokenString(SPServiceContext serviceContext, SPSecurityTokenServiceConnectionInformation stsInfo, OAuth2EndpointIdentity endpointIdentity, SPOAuth2SecurityTokenType tokenType, IEnumerable<JsonWebTokenClaim> claims)
	{
		if (null == endpointIdentity)
		{
			throw new ArgumentNullException("endpointIdentity");
		}
		ULS.SendTraceTag(1591304u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Issuing OAuth2 S2S token for identity '{0}'. tokenType: {1}", endpointIdentity, (int)tokenType);
		string text = ((stsInfo != null) ? stsInfo.ClientNameIdentifier : ((!SPSecurityTokenServiceManager.LocalOrThrow.HybridStsSelectionEnabled) ? GetTokenIssuerNameForBackwardCompatibility(serviceContext) : SPSecurityTokenServiceManager.LocalOrThrow.NameIdentifier));
		string text2;
		switch (tokenType)
		{
		case SPOAuth2SecurityTokenType.ApplicationOnly:
			try
			{
				using (new SPPerformanceCounterMonitoredScope(PCID.IssueOAuthS2SApplicationOnlyTokenLatency, "Auth.SPOAuth2SecurityTokenManager.IssueS2SAppToken"))
				{
					RawSecurityToken rawBearerToken2 = GetRawBearerToken(text, stsInfo, endpointIdentity, tokenType);
					text2 = rawBearerToken2.Value;
					SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueOAuthS2SApplicationOnlyToken, 1L);
				}
			}
			catch (Exception ex3)
			{
				SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueOAuthS2SApplicationOnlyTokenErrors, 1L);
				if (!(ex3 is ThreadAbortException))
				{
					ULS.SendExceptionTag(1623499u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex3);
				}
				throw;
			}
			break;
		case SPOAuth2SecurityTokenType.ApplicationAsUser:
			try
			{
				using (new SPPerformanceCounterMonitoredScope(PCID.IssueOAuthS2SUserDelegationTokenLatency, "Auth.SPOAuth2SecurityTokenManager.IssueUserDelegationAppToken"))
				{
					RawSecurityToken rawBearerToken = GetRawBearerToken(text, stsInfo, endpointIdentity, tokenType);
					List<JsonWebTokenClaim> list = ((claims == null) ? new List<JsonWebTokenClaim>() : new List<JsonWebTokenClaim>(claims));
					list.Add(new JsonWebTokenClaim("actortoken", rawBearerToken.Value));
					JsonWebSecurityToken token = new JsonWebSecurityToken(text, endpointIdentity.ToString(), rawBearerToken.ValidFrom, rawBearerToken.ValidTo, list);
					JsonWebSecurityTokenHandler jsonWebSecurityTokenHandler = new JsonWebSecurityTokenHandler();
					text2 = jsonWebSecurityTokenHandler.WriteTokenAsString(token);
					SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueOAuthS2SUserDelegationToken, 1L);
				}
			}
			catch (Exception ex2)
			{
				SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueOAuthS2SUserDelegationTokenErrors, 1L);
				if (!(ex2 is ThreadAbortException))
				{
					ULS.SendExceptionTag(1623500u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex2);
				}
				throw;
			}
			break;
		default:
		{
			Exception ex = new NotSupportedException("Unsupported token type requested.");
			ULS.SendExceptionTag(1623501u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex);
			throw ex;
		}
		}
		ULS.SendTraceTag(1869535u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "OAuth2 S2S Bearer Token: {0}", GetCompactJwtDisplayString(text2));
		return text2;
	}

	private static RawSecurityToken GetRawBearerToken(string nameIdentifier, SPSecurityTokenServiceConnectionInformation stsInfo, OAuth2EndpointIdentity endpointIdentity, SPOAuth2SecurityTokenType tokenType)
	{
		if (string.IsNullOrEmpty(nameIdentifier))
		{
			throw new ArgumentNullException("nameIdentifier");
		}
		if (null == endpointIdentity)
		{
			throw new ArgumentNullException("endpointIdentity");
		}
		ULS.SendTraceTag(1591306u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Getting OAuth2 actor token for identity '{0}'.", endpointIdentity);
		using (new SPMonitoredScope("Get OAuth2 actor token"))
		{
			SPOAuth2SecurityTokenCacheKey key = new SPOAuth2SecurityTokenCacheKey(nameIdentifier, tokenType, endpointIdentity);
			if (s_ActorTokenCache.TryGetValue(key, out var value))
			{
				ULS.SendTraceTag(2185035u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.High, "Token request correlation id: '{0}'.", value.OriginalCorrelationId);
			}
			else
			{
				value = ((stsInfo != null) ? RequestRawOAuthToken(stsInfo, endpointIdentity) : RequestRawSelfIssuedToken(nameIdentifier, endpointIdentity, tokenType));
				s_ActorTokenCache.Add(key, value, value.ValidTo - ApplicationTokenCacheExpirationWindow);
			}
			return value;
		}
	}

	private static RawSecurityToken RequestRawSelfIssuedToken(string nameIdentifier, OAuth2EndpointIdentity endpointIdentity, SPOAuth2SecurityTokenType tokenType)
	{
		if (null == endpointIdentity)
		{
			throw new ArgumentNullException("endpointIdentity");
		}
		string requestType = tokenType switch
		{
			SPOAuth2SecurityTokenType.ApplicationAsUser => "delegation/issue", 
			SPOAuth2SecurityTokenType.ApplicationOnly => "application/issue", 
			_ => throw new ArgumentOutOfRangeException("tokenType", (int)tokenType, "Invalid token type specified."), 
		};
		RequestApplicationSecurityToken requestApplicationSecurityToken = new RequestApplicationSecurityToken();
		requestApplicationSecurityToken.RequestType = requestType;
		requestApplicationSecurityToken.NameId = nameIdentifier;
		requestApplicationSecurityToken.AppliesTo = endpointIdentity.ToString();
		RequestApplicationSecurityToken rst = requestApplicationSecurityToken;
		RequestApplicationSecurityTokenResponse requestApplicationSecurityTokenResponse = SPApplicationSecurityTokenServiceClient.RequestSelfIssuedToken(rst);
		return new RawSecurityToken(requestApplicationSecurityTokenResponse.RawToken, requestApplicationSecurityTokenResponse.ValidFrom, requestApplicationSecurityTokenResponse.ValidTo);
	}

	private static RawSecurityToken RequestRawOAuthToken(SPSecurityTokenServiceConnectionInformation stsInfo, OAuth2EndpointIdentity endpointIdentity)
	{
		if (stsInfo == null)
		{
			throw new ArgumentNullException("stsInfo");
		}
		if (null == endpointIdentity)
		{
			throw new ArgumentNullException("endpointIdentity");
		}
		SecurityToken token = RequestAuthenticatorToken(stsInfo, stsInfo.S2SEndpointUri);
		OAuth2AccessTokenRequest request = OAuth2MessageFactory.CreateAccessTokenRequestWithAssertion(token, endpointIdentity.ToString());
		OAuth2AccessTokenResponse oAuth2AccessTokenResponse = SPOAuth2Client.RequestOAuthToken(stsInfo.S2SEndpointUri, request);
		DateTime notBefore = oAuth2AccessTokenResponse.NotBefore;
		DateTime expiresOn = oAuth2AccessTokenResponse.ExpiresOn;
		return new RawSecurityToken(oAuth2AccessTokenResponse.AccessToken, notBefore, expiresOn);
	}

	internal static SecurityToken GetAuthenticatorToken(SPServiceContext serviceContext, Uri targetUri)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (null == targetUri)
		{
			throw new ArgumentNullException("targetUri");
		}
		ULS.SendTraceTag(1591307u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Getting OAuth2 authenticator token for target '{0}'.", targetUri);
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Get OAuth2 authenticator token");
		SPSecurityTokenServiceConnectionInformation stsInfo = SPSecurityTokenServiceDiscoveryManager.DiscoverApplicationSecurityTokenService(serviceContext);
		try
		{
			SecurityToken result = RequestAuthenticatorToken(stsInfo, targetUri);
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.GetAuthenticatorToken, 1L);
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonSet(PCID.GetAuthenticatorTokenLatency, (long)sPMonitoredScope.m_ExecutionTime.ElapsedTime.TotalMilliseconds);
			ULS.SendTraceTag(2185036u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.High, "Acquired OAuth authenticator token");
			return result;
		}
		catch (Exception ex)
		{
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.GetAuthenticatorTokenErrors, 1L);
			if (!(ex is ThreadAbortException))
			{
				ULS.SendExceptionTag(1623503u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex);
			}
			throw;
		}
	}

	private static SecurityToken RequestAuthenticatorToken(SPSecurityTokenServiceConnectionInformation stsInfo, Uri targetUri)
	{
		if (stsInfo == null)
		{
			throw new ArgumentNullException("stsInfo");
		}
		if (null == targetUri)
		{
			throw new ArgumentNullException("targetUri");
		}
		string securityTokenAppliesTo = stsInfo.GetSecurityTokenAppliesTo(targetUri);
		RequestApplicationSecurityToken requestApplicationSecurityToken = new RequestApplicationSecurityToken();
		requestApplicationSecurityToken.RequestType = "authenticator/issue";
		requestApplicationSecurityToken.AppliesTo = securityTokenAppliesTo;
		requestApplicationSecurityToken.NameId = stsInfo.ClientNameIdentifier;
		RequestApplicationSecurityToken rst = requestApplicationSecurityToken;
		RequestApplicationSecurityTokenResponse requestApplicationSecurityTokenResponse = SPApplicationSecurityTokenServiceClient.RequestSelfIssuedToken(rst);
		byte[] bytes = Encoding.UTF8.GetBytes(requestApplicationSecurityTokenResponse.RawToken);
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("wsse", "BinarySecurityToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
		xmlElement.SetAttribute("ValueType", "http://oauth.net/grant_type/jwt/1.0/bearer");
		xmlElement.SetAttribute("EncodingType", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-soap-message-security-1.0#Base64Binary");
		xmlElement.InnerText = Convert.ToBase64String(bytes);
		return new GenericXmlSecurityToken(xmlElement, null, requestApplicationSecurityTokenResponse.ValidFrom, requestApplicationSecurityTokenResponse.ValidTo, null, null, null);
	}

	internal static JsonWebSecurityToken GetImpersonationToken(JsonWebSecurityToken primaryToken)
	{
		if (primaryToken == null)
		{
			throw new ArgumentNullException("primaryToken");
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(2168400u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Requesting an impersonation token for primary token '{0}'.", GetJwtDisplayString(primaryToken));
		}
		try
		{
			using (new SPMonitoredScope("Request impersonation token"))
			{
				RequestApplicationSecurityToken requestApplicationSecurityToken = new RequestApplicationSecurityToken();
				requestApplicationSecurityToken.RequestType = "impersonation/issue";
				requestApplicationSecurityToken.AppliesTo = "local";
				requestApplicationSecurityToken.OnBehalfOf = primaryToken;
				RequestApplicationSecurityToken rst = requestApplicationSecurityToken;
				RequestApplicationSecurityTokenResponse requestApplicationSecurityTokenResponse = SPApplicationSecurityTokenServiceClient.RequestSelfIssuedToken(rst);
				if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(2168401u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Impersonation Token: {0}", (requestApplicationSecurityTokenResponse == null) ? "(null)" : GetJwtDisplayString(requestApplicationSecurityTokenResponse.Token));
				}
				return requestApplicationSecurityTokenResponse.Token;
			}
		}
		catch (Exception ex)
		{
			if (!(ex is ThreadAbortException))
			{
				ULS.SendExceptionTag(2168402u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex);
			}
			throw;
		}
	}

	internal static string IssueLoopbackTokenString(Uri endpointAddress, SPUser user, string applicationContext, out DateTime validTo)
	{
		ULS.SendTraceTag(2397696u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Issuing loopback token for SPUser for endpoint '{0}'.", endpointAddress);
		using (new SPMonitoredScope("Issue loopback token for SPUser"))
		{
			SPIdentityContext identityContext = SPIdentityContext.Create(user);
			return IssueLoopbackTokenString(endpointAddress, identityContext, applicationContext, out validTo);
		}
	}

	internal static string IssueProofTokenString(Uri endpointAddress, out SymmetricSecurityKey securityKey, out DateTime expiry)
	{
		securityKey = null;
		ULS.SendTraceTag(3536898u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Issuing a proof token.");
		try
		{
			using (new SPMonitoredScope("Issue a proof token"))
			{
				OAuth2EndpointIdentity oAuth2EndpointIdentity = OAuth2EndpointIdentity.Create("*", "00000003-0000-0ff1-ce00-000000000000", endpointAddress);
				JsonWebSecurityToken jsonWebSecurityToken = new JsonWebSecurityToken("local", oAuth2EndpointIdentity.ToString(), DateTime.UtcNow, DateTime.UtcNow, new List<JsonWebTokenClaim>());
				OAuth2EndpointIdentity oAuth2EndpointIdentity2 = OAuth2EndpointIdentity.Create("*", "00000003-0000-0ff1-ce00-000000000000", null);
				RequestApplicationSecurityToken requestApplicationSecurityToken = new RequestApplicationSecurityToken();
				requestApplicationSecurityToken.RequestType = "proof/issue";
				requestApplicationSecurityToken.AppliesTo = jsonWebSecurityToken.Audience;
				requestApplicationSecurityToken.OnBehalfOf = jsonWebSecurityToken;
				requestApplicationSecurityToken.NameId = oAuth2EndpointIdentity2.ToString();
				RequestApplicationSecurityToken rst = requestApplicationSecurityToken;
				RequestApplicationSecurityTokenResponse requestApplicationSecurityTokenResponse = SPApplicationSecurityTokenServiceClient.RequestSelfIssuedToken(rst);
				securityKey = new InMemorySymmetricSecurityKey(Convert.FromBase64String(requestApplicationSecurityTokenResponse.RequestedProofKey));
				if (securityKey == null)
				{
					ULS.SendTraceTag(3536899u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "Failed to issue a symmetric security key.");
					throw new InvalidOperationException("Couldn't generate a Symmetric Security Key");
				}
				expiry = requestApplicationSecurityTokenResponse.ValidTo;
				return requestApplicationSecurityTokenResponse.RawToken;
			}
		}
		catch (Exception ex)
		{
			if (!(ex is ThreadAbortException))
			{
				ULS.SendExceptionTag(3536900u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex);
			}
			throw;
		}
	}

	internal static string IssueLoopbackTokenString(Uri endpointAddress, SPIdentityContext identityContext, string applicationContext, out DateTime validTo)
	{
		validTo = DateTime.MinValue;
		if (null == endpointAddress)
		{
			throw new ArgumentNullException("endpointAddress");
		}
		ULS.SendTraceTag(1591305u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Issuing loopback token for SPIdentityContext for endpoint '{0}'.", endpointAddress);
		try
		{
			using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Issue loopback token");
			SPServiceContext current = SPServiceContext.Current;
			string realm = SPSecurityTokenServiceDiscoveryManager.AuthenticationRealmForContext(current);
			string clientId = "wopi";
			List<JsonWebTokenClaim> list = new List<JsonWebTokenClaim>();
			foreach (Claim loopbackClaim in identityContext.GetLoopbackClaims())
			{
				list.Add(new JsonWebTokenClaim(loopbackClaim.ClaimType, loopbackClaim.Value));
			}
			JsonWebSecurityToken onBehalfOf = new JsonWebSecurityToken("local", "*", DateTime.UtcNow, DateTime.UtcNow, list);
			OAuth2EndpointIdentity endpointIdentity = OAuth2EndpointIdentity.Create(realm, clientId, endpointAddress);
			RawSecurityToken rawSecurityToken = RequestRawLoopbackToken(endpointIdentity, onBehalfOf, applicationContext);
			validTo = rawSecurityToken.ValidTo;
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueLoopbackToken, 1L);
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonSet(PCID.IssueLoopbackTokenLatency, (long)sPMonitoredScope.m_ExecutionTime.ElapsedTime.TotalMilliseconds);
			ULS.SendTraceTag(1869536u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "S2S Loopback Token: {0}", GetCompactJwtDisplayString(rawSecurityToken.Value));
			return rawSecurityToken.Value;
		}
		catch (Exception ex)
		{
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueLoopbackTokenErrors, 1L);
			if (!(ex is ThreadAbortException))
			{
				ULS.SendExceptionTag(1623502u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex);
			}
			throw;
		}
	}

	internal static string IssueVerificationLoopbackTokenString(Uri endpointAddress, SPUser user, string applicationContext, out DateTime validTo)
	{
		if (null == endpointAddress)
		{
			throw new ArgumentNullException("endpointAddress");
		}
		validTo = DateTime.MinValue;
		ULS.SendTraceTag(6624846u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Issuing verification loopback token for SPUser for endpoint '{0}'.", endpointAddress);
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Issue verification loopback token for SPUser");
		try
		{
			SPIdentityContext sPIdentityContext = SPIdentityContext.Create(user);
			SPServiceContext current = SPServiceContext.Current;
			string realm = SPSecurityTokenServiceDiscoveryManager.AuthenticationRealmForContext(current);
			string clientId = "wopi";
			List<JsonWebTokenClaim> list = new List<JsonWebTokenClaim>();
			foreach (Claim verificationLoopbackClaim in sPIdentityContext.GetVerificationLoopbackClaims())
			{
				list.Add(new JsonWebTokenClaim(verificationLoopbackClaim.ClaimType, verificationLoopbackClaim.Value));
			}
			list.Add(new JsonWebTokenClaim(SPServerToServerProtocolConstants.RequiresAuthenticationTokenClaimType, "true"));
			JsonWebSecurityToken onBehalfOf = new JsonWebSecurityToken("local", "*", DateTime.UtcNow, DateTime.UtcNow, list);
			OAuth2EndpointIdentity endpointIdentity = OAuth2EndpointIdentity.Create(realm, clientId, endpointAddress);
			RawSecurityToken rawSecurityToken = RequestRawLoopbackToken(endpointIdentity, onBehalfOf, applicationContext);
			validTo = rawSecurityToken.ValidTo;
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueLoopbackToken, 1L);
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonSet(PCID.IssueLoopbackTokenLatency, (long)sPMonitoredScope.m_ExecutionTime.ElapsedTime.TotalMilliseconds);
			ULS.SendTraceTag(6624847u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "S2S Verification Loopback Token: {0}", GetCompactJwtDisplayString(rawSecurityToken.Value));
			return rawSecurityToken.Value;
		}
		catch (ThreadAbortException)
		{
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueLoopbackTokenErrors, 1L);
			throw;
		}
		catch (Exception ex2)
		{
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.IssueLoopbackTokenErrors, 1L);
			ULS.SendExceptionTag(6624848u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex2);
			throw;
		}
	}

	private static RawSecurityToken RequestRawLoopbackToken(OAuth2EndpointIdentity endpointIdentity, JsonWebSecurityToken onBehalfOf, string applicationContext)
	{
		RequestApplicationSecurityToken requestApplicationSecurityToken = new RequestApplicationSecurityToken();
		requestApplicationSecurityToken.RequestType = "loopback/issue";
		requestApplicationSecurityToken.AppliesTo = endpointIdentity.ToString();
		requestApplicationSecurityToken.OnBehalfOf = onBehalfOf;
		requestApplicationSecurityToken.ApplicationContext = applicationContext;
		RequestApplicationSecurityToken rst = requestApplicationSecurityToken;
		RequestApplicationSecurityTokenResponse requestApplicationSecurityTokenResponse = SPApplicationSecurityTokenServiceClient.RequestSelfIssuedToken(rst);
		return new RawSecurityToken(requestApplicationSecurityTokenResponse.RawToken, requestApplicationSecurityTokenResponse.ValidFrom, requestApplicationSecurityTokenResponse.ValidTo);
	}

	internal static string GetJwtDisplayString(JsonWebSecurityToken token)
	{
		if (token == null)
		{
			return "(null)";
		}
		return token.ToString();
	}

	internal static string GetCompactJwtDisplayString(string jwtString)
	{
		string result = string.Empty;
		if (jwtString != null)
		{
			int num = jwtString.IndexOf('.', 0);
			if (++num > 0)
			{
				num = jwtString.IndexOf('.', num);
				if (num >= 0)
				{
					result = jwtString.Substring(0, num);
				}
			}
		}
		return result;
	}
}
