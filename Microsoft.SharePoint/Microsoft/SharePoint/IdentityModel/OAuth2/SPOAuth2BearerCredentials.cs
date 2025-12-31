using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Runtime.Serialization.Json;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.IdentityModel.S2S.Tokens;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.IdentityModel.OAuth2;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPOAuth2BearerCredentials : OAuth2BearerCredentials
{
	private const string TokenTypeElementName = "typ";

	private const string IdentityKeyElementName = "idk";

	private const string IdentityProviderElementName = "idp";

	private const string ClientIdElementName = "cid";

	private const string RealmElementName = "rlm";

	private SPIdentityContext _identity;

	private string _clientId;

	private string _realm;

	private SPServiceContext _serviceContext;

	private bool _isM4ElevationBehaviorEnabled;

	private string ClientId => _clientId;

	private string Realm => _realm;

	private SPOAuth2BearerCredentials(SPServiceContext serviceContext, string clientId, string realm, SPIdentityContext identity)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		if (identity == null)
		{
			throw new ArgumentNullException("identity");
		}
		_serviceContext = serviceContext;
		_identity = identity;
		_clientId = clientId;
		_realm = realm;
	}

	public static SPOAuth2BearerCredentials Create(SPIdentityContext identity)
	{
		return Create(identity, null, null);
	}

	public static SPOAuth2BearerCredentials Create(SPIdentityContext identity, string clientId, string realm)
	{
		SPOAuth2BearerCredentials sPOAuth2BearerCredentials = new SPOAuth2BearerCredentials(SPServiceContext.Current, clientId, realm, identity);
		sPOAuth2BearerCredentials._isM4ElevationBehaviorEnabled = true;
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(2168397u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Created OAuth2 bearer credentials: {0}", sPOAuth2BearerCredentials.ToString());
		}
		return sPOAuth2BearerCredentials;
	}

	internal override string GetBearerToken(HttpAuthenticationChallenge[] challenges, WebRequest webRequest)
	{
		if (webRequest == null)
		{
			throw new ArgumentNullException("webRequest");
		}
		SPSecurityTokenServiceManager localOrThrow = SPSecurityTokenServiceManager.LocalOrThrow;
		if (!localOrThrow.AllowOAuthOverHttp && !Uri.UriSchemeHttps.Equals(webRequest.RequestUri.Scheme, StringComparison.OrdinalIgnoreCase))
		{
			throw new SPException(SPResource.GetString("RequestRequiresSSL", webRequest.RequestUri.ToString()));
		}
		SPSecurityTokenServiceConnectionInformation stsInfo;
		HttpAuthenticationChallenge selectedChallenge;
		if (localOrThrow.HybridStsSelectionEnabled)
		{
			SelectTokenIssuer(challenges, out stsInfo, out selectedChallenge);
		}
		else
		{
			SelectTokenIssuerForBackwardCompatibility(challenges, out stsInfo, out selectedChallenge);
		}
		if (selectedChallenge == null)
		{
			return null;
		}
		OAuth2EndpointIdentity endpointIdentity = DiscoverEndpointIdentity(selectedChallenge, webRequest);
		SPOAuth2SecurityTokenType tokenType;
		IEnumerable<JsonWebTokenClaim> claims;
		if (_identity.IsElevated || (_isM4ElevationBehaviorEnabled && SPIdentityContext.IsThreadElevated))
		{
			ULS.SendTraceTag(2168398u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Using elevated OAuth2 bearer credentials.");
			tokenType = SPOAuth2SecurityTokenType.ApplicationOnly;
			claims = null;
		}
		else
		{
			ULS.SendTraceTag(2168399u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Using delegated user OAuth2 bearer credentials.");
			tokenType = SPOAuth2SecurityTokenType.ApplicationAsUser;
			claims = _identity.GetOutboundS2SClaims();
		}
		string result = SPOAuth2SecurityTokenManager.IssueBearerTokenString(_serviceContext, stsInfo, endpointIdentity, tokenType, claims);
		webRequest?.Headers.Remove(HttpRequestHeader.Authorization);
		return result;
	}

	private void SelectTokenIssuer(HttpAuthenticationChallenge[] challenges, out SPSecurityTokenServiceConnectionInformation stsInfo, out HttpAuthenticationChallenge selectedChallenge)
	{
		stsInfo = null;
		selectedChallenge = null;
		if (challenges == null)
		{
			return;
		}
		string nameIdentifier = SPSecurityTokenServiceManager.LocalOrThrow.NameIdentifier;
		foreach (HttpAuthenticationChallenge httpAuthenticationChallenge in challenges)
		{
			if (httpAuthenticationChallenge == null)
			{
				continue;
			}
			if (selectedChallenge == null)
			{
				selectedChallenge = httpAuthenticationChallenge;
			}
			foreach (string trustedIssuer in httpAuthenticationChallenge.TrustedIssuers)
			{
				if (SPTrustedIssuerComparer.Matches(trustedIssuer, nameIdentifier))
				{
					selectedChallenge = httpAuthenticationChallenge;
					stsInfo = null;
					return;
				}
			}
		}
		SPSecurityTokenServiceDiscoveryManager.TryDiscoverApplicationSecurityTokenService(_serviceContext, _identity, out stsInfo);
	}

	private OAuth2EndpointIdentity DiscoverEndpointIdentity(HttpAuthenticationChallenge challenge, WebRequest webRequest)
	{
		string realm = ResolveChallengeParameter(challenge, "realm", _realm);
		string clientId = ResolveChallengeParameter(challenge, "client_id", _clientId);
		return OAuth2EndpointIdentity.Create(realm, clientId, webRequest.RequestUri);
	}

	private static string ResolveChallengeParameter(HttpAuthenticationChallenge challenge, string parameterName, string specifiedValue)
	{
		string text = null;
		if (challenge != null)
		{
			text = challenge.GetParameter(parameterName);
		}
		if (string.IsNullOrWhiteSpace(specifiedValue))
		{
			if (text != null)
			{
				return text;
			}
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Authentication {0} value must be specified either in the request or in the challenge.", new object[1] { parameterName }));
		}
		if (string.IsNullOrWhiteSpace(text) || string.Compare(specifiedValue, text, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return specifiedValue;
		}
		throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "The specified authentication {0} value '{1}' does not match the server authentication {0} value '{2}'.", new object[3] { parameterName, specifiedValue, text }));
	}

	public static SPOAuth2BearerCredentials Create()
	{
		return Create(null, null);
	}

	public static SPOAuth2BearerCredentials Create(string clientId, string realm)
	{
		SPOAuth2BearerCredentials sPOAuth2BearerCredentials = new SPOAuth2BearerCredentials(SPServiceContext.Current, clientId, realm, SPIdentityContext.Current);
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(1869529u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Created OAuth2 bearer credentials: {0}", sPOAuth2BearerCredentials.ToString());
		}
		return sPOAuth2BearerCredentials;
	}

	private void SelectTokenIssuerForBackwardCompatibility(HttpAuthenticationChallenge[] challenges, out SPSecurityTokenServiceConnectionInformation stsInfo, out HttpAuthenticationChallenge selectedChallenge)
	{
		stsInfo = null;
		selectedChallenge = null;
		foreach (HttpAuthenticationChallenge httpAuthenticationChallenge in challenges)
		{
			if (httpAuthenticationChallenge != null)
			{
				selectedChallenge = httpAuthenticationChallenge;
				break;
			}
		}
		SPSecurityTokenServiceDiscoveryManager.TryDiscoverApplicationSecurityTokenService(_serviceContext, out stsInfo);
	}

	public void WriteTo(Stream stream, IIdentityClaimsResolver resolver)
	{
		if (stream == null)
		{
			throw new ArgumentNullException("stream");
		}
		if (resolver == null)
		{
			throw new ArgumentNullException("resolver");
		}
		ULS.SendTraceTag(1591302u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Serializing OAuth2 bearer credentials.");
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Serializing OAuth2 bearer credentials");
		try
		{
			SPOAuth2SecurityTokenType sPOAuth2SecurityTokenType = ((!_identity.IsElevated) ? SPOAuth2SecurityTokenType.ApplicationAsUser : SPOAuth2SecurityTokenType.ApplicationOnly);
			using XmlWriter xmlWriter = JsonReaderWriterFactory.CreateJsonWriter(stream, Encoding.UTF8, ownsStream: false);
			xmlWriter.WriteStartElement("root", null);
			xmlWriter.WriteAttributeString("type", "object");
			xmlWriter.WriteStartElement("typ");
			xmlWriter.WriteAttributeString("type", "number");
			xmlWriter.WriteValue((int)sPOAuth2SecurityTokenType);
			xmlWriter.WriteEndElement();
			if (SPOAuth2SecurityTokenType.ApplicationAsUser == sPOAuth2SecurityTokenType)
			{
				IEnumerable<Claim> identityResolverClaims = _identity.GetIdentityResolverClaims();
				byte[] identityKey = resolver.GetIdentityKey(identityResolverClaims);
				if (identityKey != null)
				{
					xmlWriter.WriteStartElement("idk");
					xmlWriter.WriteBase64(identityKey, 0, identityKey.Length);
					xmlWriter.WriteEndElement();
				}
			}
			if (ClientId != null)
			{
				xmlWriter.WriteElementString("cid", ClientId);
			}
			if (Realm != null)
			{
				xmlWriter.WriteElementString("rlm", Realm);
			}
			xmlWriter.WriteEndElement();
			xmlWriter.Flush();
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.SerializeOAuthS2SCredentials, 1L);
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonSet(PCID.SerializeOAuthS2SCredentialsLatency, (long)sPMonitoredScope.m_ExecutionTime.ElapsedTime.TotalMilliseconds);
		}
		catch (Exception ex)
		{
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.SerializeOAuthS2SCredentialsErrors, 1L);
			if (!(ex is ThreadAbortException))
			{
				ULS.SendExceptionTag(1639771u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex);
			}
			throw;
		}
	}

	public static SPOAuth2BearerCredentials ReadFrom(Stream stream, IIdentityClaimsResolver resolver)
	{
		if (stream == null)
		{
			throw new ArgumentNullException("stream");
		}
		if (resolver == null)
		{
			throw new ArgumentNullException("resolver");
		}
		ULS.SendTraceTag(1591303u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "Deserializing OAuth2 bearer credentials.");
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Deserializing OAuth2 bearer credentials");
		try
		{
			SPOAuth2SecurityTokenType sPOAuth2SecurityTokenType = SPOAuth2SecurityTokenType.Invalid;
			byte[] array = null;
			string clientId = null;
			string realm = null;
			using (XmlDictionaryReader xmlDictionaryReader = JsonReaderWriterFactory.CreateJsonReader(stream, Encoding.UTF8, XmlDictionaryReaderQuotas.Max, null))
			{
				xmlDictionaryReader.MoveToContent();
				while (!xmlDictionaryReader.EOF)
				{
					if (xmlDictionaryReader.NodeType == XmlNodeType.Element)
					{
						if (xmlDictionaryReader.LocalName == "typ")
						{
							sPOAuth2SecurityTokenType = (SPOAuth2SecurityTokenType)xmlDictionaryReader.ReadElementContentAsInt();
							continue;
						}
						if (xmlDictionaryReader.LocalName == "idk")
						{
							array = xmlDictionaryReader.ReadElementContentAsBase64();
							continue;
						}
						if (xmlDictionaryReader.LocalName == "cid")
						{
							clientId = xmlDictionaryReader.ReadElementContentAsString();
							continue;
						}
						if (xmlDictionaryReader.LocalName == "rlm")
						{
							realm = xmlDictionaryReader.ReadElementContentAsString();
							continue;
						}
					}
					xmlDictionaryReader.Read();
				}
			}
			IEnumerable<Claim> enumerable;
			switch (sPOAuth2SecurityTokenType)
			{
			case SPOAuth2SecurityTokenType.Invalid:
				throw new InvalidOperationException("Invalid credential type while reading credentials.");
			case SPOAuth2SecurityTokenType.ApplicationOnly:
				enumerable = null;
				break;
			case SPOAuth2SecurityTokenType.ApplicationAsUser:
				if (SPSecurity.ImpersonatingSelf)
				{
					sPOAuth2SecurityTokenType = SPOAuth2SecurityTokenType.ApplicationOnly;
					enumerable = null;
					break;
				}
				if (array == null)
				{
					throw new InvalidOperationException("Invalid user identity key while reading credentials.");
				}
				enumerable = resolver.GetIdentityClaims(array);
				if (enumerable != null)
				{
					break;
				}
				throw new InvalidOperationException("No claims resolved from user identity key while reading credentials.");
			default:
				throw new NotSupportedException("Unsupported credential type while reading credentials.");
			}
			SPIdentityContext identity = SPIdentityContext.DoNotCallThisTemporaryApi(sPOAuth2SecurityTokenType, enumerable);
			SPOAuth2BearerCredentials result = new SPOAuth2BearerCredentials(SPServiceContext.Current, clientId, realm, identity);
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.DeserializeOAuthS2SCredentials, 1L);
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonSet(PCID.DeserializeOAuthS2SCredentialsLatency, (long)sPMonitoredScope.m_ExecutionTime.ElapsedTime.TotalMilliseconds);
			return result;
		}
		catch (Exception ex)
		{
			SPAuthenticationPerformanceCounters.PerfmonInstance.PerfmonIncrement(PCID.DeserializeOAuthS2SCredentialsErrors, 1L);
			if (!(ex is ThreadAbortException))
			{
				ULS.SendExceptionTag(1639772u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ex);
			}
			throw;
		}
	}

	public override string ToString()
	{
		using MemoryStream memoryStream = new MemoryStream();
		using (XmlDictionaryWriter xmlDictionaryWriter = JsonReaderWriterFactory.CreateJsonWriter(memoryStream, Encoding.UTF8, ownsStream: false))
		{
			xmlDictionaryWriter.WriteStartElement("root", null);
			xmlDictionaryWriter.WriteAttributeString("type", "object");
			if (_clientId != null)
			{
				xmlDictionaryWriter.WriteStartElement("clientId");
				xmlDictionaryWriter.WriteValue(_clientId);
				xmlDictionaryWriter.WriteEndElement();
			}
			if (_realm != null)
			{
				xmlDictionaryWriter.WriteStartElement("realm");
				xmlDictionaryWriter.WriteValue(_realm);
				xmlDictionaryWriter.WriteEndElement();
			}
			if (null != _serviceContext.SiteSubscriptionId && _serviceContext.SiteSubscriptionId != SPSiteSubscriptionIdentifier.Default)
			{
				xmlDictionaryWriter.WriteStartElement("siteSubscription");
				xmlDictionaryWriter.WriteValue(_serviceContext.SiteSubscriptionId.ToString());
				xmlDictionaryWriter.WriteEndElement();
			}
			IEnumerable<JsonWebTokenClaim> outboundS2SClaims = _identity.GetOutboundS2SClaims();
			if (_identity != null && outboundS2SClaims != null)
			{
				xmlDictionaryWriter.WriteStartElement("claims");
				xmlDictionaryWriter.WriteAttributeString("type", "object");
				foreach (JsonWebTokenClaim item in outboundS2SClaims)
				{
					xmlDictionaryWriter.WriteStartElement(item.ClaimType);
					xmlDictionaryWriter.WriteValue(item.Value);
					xmlDictionaryWriter.WriteEndElement();
				}
				xmlDictionaryWriter.WriteEndElement();
			}
			if (_isM4ElevationBehaviorEnabled)
			{
				xmlDictionaryWriter.WriteStartElement("_isM4ElevationBehaviorEnabled");
				xmlDictionaryWriter.WriteValue(_isM4ElevationBehaviorEnabled);
				xmlDictionaryWriter.WriteEndElement();
			}
			xmlDictionaryWriter.WriteEndElement();
		}
		return Encoding.UTF8.GetString(memoryStream.ToArray());
	}
}
