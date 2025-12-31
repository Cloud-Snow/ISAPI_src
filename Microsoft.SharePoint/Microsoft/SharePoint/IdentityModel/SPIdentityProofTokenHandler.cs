using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IdentityModel.Selectors;
using System.IdentityModel.Tokens;
using System.ServiceModel.Security.Tokens;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.IdentityModel.S2S.Tokens;
using Microsoft.IdentityModel.SecurityTokenService;
using Microsoft.IdentityModel.Tokens;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.IdentityModel;

internal class SPIdentityProofTokenHandler : Microsoft.IdentityModel.Tokens.SecurityTokenHandler
{
	private const string TokenTypeIdentifier = "http://oauth.net/grant_type/jwt/1.0/identityAndProof";

	private const string BinaryTokenNamespace = "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd";

	private const string IdNamespace = "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd";

	private const string EncodingType = "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-soap-message-security-1.0#Base64Binary";

	private const string BinarySecurityTokenLocalName = "BinarySecurityToken";

	private const string BinarySecurityTokenLocalNamePrefix = "wsse";

	private const string IdLocalName = "Id";

	private const string IdLocalNamePrefix = "wsu";

	private const string ValueTypeAttributeName = "ValueType";

	private const string EncodingTypeLocalName = "EncodingType";

	private const string IdentityTokenLocalName = "identity";

	private const string ProofTokenLocalName = "proof";

	private Microsoft.IdentityModel.SecurityTokenService.X509EncryptingCredentials m_ProofKeyEncryptingCredentials;

	private CreateSecurityTokenHandlerCollection m_CreateSecurityTokenHandlerCollectionCallback;

	public override Type TokenType => typeof(SPIdentityProofToken);

	public override bool CanWriteToken => true;

	public override bool CanValidateToken => true;

	internal SPIdentityProofTokenHandler()
	{
	}

	public SPIdentityProofTokenHandler(Microsoft.IdentityModel.SecurityTokenService.X509EncryptingCredentials proofKeyEncryptingCredentials)
	{
		m_ProofKeyEncryptingCredentials = proofKeyEncryptingCredentials;
	}

	internal void SetCreateSecurityTokenHandlerCollectionCallback(CreateSecurityTokenHandlerCollection callback)
	{
		m_CreateSecurityTokenHandlerCollectionCallback = callback;
	}

	public override bool CanReadToken(XmlReader reader)
	{
		if (reader.IsStartElement("BinarySecurityToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"))
		{
			return reader.GetAttribute("ValueType", null) == "http://oauth.net/grant_type/jwt/1.0/identityAndProof";
		}
		return false;
	}

	public override void WriteToken(XmlWriter writer, SecurityToken token)
	{
		if (!(token is SPIdentityProofToken sPIdentityProofToken))
		{
			base.WriteToken(writer, token);
			return;
		}
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		writer.WriteStartElement("wsse", "BinarySecurityToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
		if (token.Id != null)
		{
			writer.WriteAttributeString("wsu", "Id", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd", token.Id);
		}
		writer.WriteAttributeString("ValueType", null, "http://oauth.net/grant_type/jwt/1.0/identityAndProof");
		writer.WriteAttributeString("EncodingType", null, "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-soap-message-security-1.0#Base64Binary");
		writer.WriteStartElement("identity", "BinarySecurityToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
		if (base.ContainingCollection != null)
		{
			base.ContainingCollection.WriteToken(writer, sPIdentityProofToken.IdentityToken);
		}
		writer.WriteEndElement();
		writer.WriteStartElement("proof", "BinarySecurityToken", "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd");
		if (base.ContainingCollection != null)
		{
			base.ContainingCollection.WriteToken(writer, sPIdentityProofToken.ProofToken);
		}
		writer.WriteEndElement();
		writer.WriteEndElement();
	}

	public override SecurityToken ReadToken(XmlReader reader)
	{
		SecurityToken identityToken = null;
		SecurityToken proofToken = null;
		string text = "";
		string text2 = "";
		reader.MoveToContent();
		using (XmlDictionaryReader xmlDictionaryReader = XmlDictionaryReader.CreateDictionaryReader(reader))
		{
			string attribute = xmlDictionaryReader.GetAttribute("EncodingType", null);
			string text3;
			if ((text3 = attribute) != null && !(text3 == "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-soap-message-security-1.0#Base64Binary"))
			{
				ULS.SendTraceTag(3536855u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "SPIdentityProofTokenHandler: Token has an unsupported encoding type. Found: '{0}', Expected: '{1}'", attribute, "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-soap-message-security-1.0#Base64Binary");
				throw new XmlException(string.Format(CultureInfo.InvariantCulture, "Unsupported encoding type: {0}", new object[1] { attribute }));
			}
			bool flag = false;
			bool flag2 = false;
			while ((!flag || !flag2) && xmlDictionaryReader.Read())
			{
				if (!flag && reader.Prefix == "identity")
				{
					xmlDictionaryReader.Read();
					text = xmlDictionaryReader.ReadOuterXml();
					flag = true;
				}
				else if (!flag2 && reader.Prefix == "proof")
				{
					xmlDictionaryReader.Read();
					text2 = xmlDictionaryReader.ReadOuterXml();
					flag2 = true;
				}
			}
		}
		if (string.IsNullOrWhiteSpace(text2) || string.IsNullOrWhiteSpace(text))
		{
			ULS.SendTraceTag(3536856u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "SPIdentityProofTokenHandler: Couldn't find a proof and identity tokens in input. ProofTokenXml: '{0}', IdentityTokenXml: '{1}'", text2, text);
			throw new XmlException(string.Format(CultureInfo.InvariantCulture, "Couldn't find required tokens."));
		}
		try
		{
			using XmlReader reader2 = XmlReader.Create(new StringReader(text2));
			proofToken = OnReadToken(reader2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3536857u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "SPIdentityProofTokenHandler: Proof token couldn't be read properly. ProofTokenXml: '{0}'. Exception: {1}", text2, ex.ToString());
			throw;
		}
		try
		{
			using XmlReader reader3 = XmlReader.Create(new StringReader(text));
			identityToken = OnReadToken(reader3, proofToken);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(3536858u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "SPIdentityProofTokenHandler: Identity token couldn't be read properly. IdentityTokenXml: '{0}'. Exception: {1}", text, ex2.ToString());
			throw;
		}
		return new SPIdentityProofToken(identityToken, proofToken);
	}

	protected virtual SecurityToken OnReadToken(XmlReader reader, SecurityToken proofToken)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		if (proofToken == null)
		{
			throw new ArgumentNullException("proofToken");
		}
		Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection securityTokenHandlerCollection = CreateSecurityTokenHandlerCollectionWithProofToken(proofToken);
		ULS.SendTraceTag(3536859u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "SPIdentityProofTokenHandler: Created a security token handler collection of '{0}' handlers.", securityTokenHandlerCollection.Count);
		return securityTokenHandlerCollection.ReadToken(reader);
	}

	private Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection CreateSecurityTokenHandlerCollectionWithProofToken(SecurityToken proofToken)
	{
		if (proofToken == null)
		{
			throw new ArgumentNullException("proofToken");
		}
		IEnumerable<Microsoft.IdentityModel.Tokens.SecurityTokenHandler> enumerable = OnCreateSecurityTokenCollection();
		Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection securityTokenHandlerCollection = new Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection();
		foreach (Microsoft.IdentityModel.Tokens.SecurityTokenHandler item in enumerable)
		{
			securityTokenHandlerCollection.AddOrReplace(item);
		}
		IClaimsIdentity firstIdentity = GetFirstIdentity(proofToken);
		if (firstIdentity != null)
		{
			byte[] array = ExtractProofKey(firstIdentity);
			if (array != null)
			{
				securityTokenHandlerCollection.Configuration.AudienceRestriction = new Microsoft.IdentityModel.Tokens.AudienceRestriction(AudienceUriMode.Never);
				securityTokenHandlerCollection.Configuration.IssuerNameRegistry = CreateIssuerNameRegistry(array, firstIdentity);
				securityTokenHandlerCollection.Configuration.IssuerTokenResolver = CreateIssuerTokenResolver(array);
				foreach (Microsoft.IdentityModel.Tokens.SecurityTokenHandler item2 in securityTokenHandlerCollection)
				{
					item2.Configuration = securityTokenHandlerCollection.Configuration;
				}
			}
			else
			{
				ULS.SendTraceTag(3536860u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Medium, "SPIdentityProofTokenHandler: Couldn't extract proof key from proof token. Building a standard security token collection");
			}
		}
		else
		{
			ULS.SendTraceTag(3536861u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Medium, "SPIdentityProofTokenHandler: Couldn't build proof token IClaimsIdentity. Building a standard security token collection");
		}
		return securityTokenHandlerCollection;
	}

	private Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection CreateSecurityTokenHandlerCollectionForProofToken()
	{
		IEnumerable<Microsoft.IdentityModel.Tokens.SecurityTokenHandler> enumerable = OnCreateSecurityTokenCollection();
		Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection securityTokenHandlerCollection = new Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection();
		foreach (Microsoft.IdentityModel.Tokens.SecurityTokenHandler item in enumerable)
		{
			securityTokenHandlerCollection.AddOrReplace(item);
		}
		securityTokenHandlerCollection.Configuration.AudienceRestriction = new Microsoft.IdentityModel.Tokens.AudienceRestriction(AudienceUriMode.Never);
		if (base.Configuration != null)
		{
			securityTokenHandlerCollection.Configuration.IssuerNameRegistry = base.Configuration.IssuerNameRegistry;
			securityTokenHandlerCollection.Configuration.IssuerTokenResolver = base.Configuration.IssuerTokenResolver;
		}
		foreach (Microsoft.IdentityModel.Tokens.SecurityTokenHandler item2 in securityTokenHandlerCollection)
		{
			item2.Configuration = securityTokenHandlerCollection.Configuration;
		}
		return securityTokenHandlerCollection;
	}

	private Microsoft.IdentityModel.Tokens.IssuerNameRegistry CreateIssuerNameRegistry(byte[] symmetricKey, IClaimsIdentity proofTokenIdentity)
	{
		SymmetricKeyIssuerNameRegistry symmetricKeyIssuerNameRegistry = new SymmetricKeyIssuerNameRegistry();
		symmetricKeyIssuerNameRegistry.AddTrustedIssuer(symmetricKey, proofTokenIdentity.GetUniqueIssuerName());
		return symmetricKeyIssuerNameRegistry;
	}

	protected virtual IEnumerable<Microsoft.IdentityModel.Tokens.SecurityTokenHandler> OnCreateSecurityTokenCollection()
	{
		IEnumerable<Microsoft.IdentityModel.Tokens.SecurityTokenHandler> enumerable;
		if (m_CreateSecurityTokenHandlerCollectionCallback != null)
		{
			enumerable = m_CreateSecurityTokenHandlerCollectionCallback();
			if (enumerable == null)
			{
				ULS.SendTraceTag(3536862u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "SPIdentityProofTokenHandler: Couldn't create a security token handler collection");
				throw new InvalidOperationException("Couldn't create a security token handler collection");
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose))
			{
				foreach (Microsoft.IdentityModel.Tokens.SecurityTokenHandler item in enumerable)
				{
					ULS.SendTraceTag(3536863u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "SPIdentityProofTokenHandler: Added handler '{0}' to collection.", item);
				}
			}
		}
		else
		{
			List<Microsoft.IdentityModel.Tokens.SecurityTokenHandler> list = new List<Microsoft.IdentityModel.Tokens.SecurityTokenHandler>();
			list.Add(new JsonWebSecurityTokenHandler());
			enumerable = list;
			ULS.SendTraceTag(3536864u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "SPIdentityProofTokenHandler: Created default security token handler collection with JsonWebSecurityTokenHandler");
		}
		return enumerable;
	}

	protected virtual SecurityTokenResolver CreateIssuerTokenResolver(byte[] symmetricKey)
	{
		if (symmetricKey == null)
		{
			throw new ArgumentNullException("symmetricKey");
		}
		return SPSymmetricKeyIssuerTokenResolver.Create(new BinarySecretSecurityToken(symmetricKey));
	}

	private IClaimsIdentity GetFirstIdentity(SecurityToken token)
	{
		if (token == null)
		{
			throw new ArgumentNullException("token");
		}
		IClaimsIdentity result = null;
		ClaimsIdentityCollection claimsIdentityCollection = ValidateToken(token);
		if (claimsIdentityCollection != null && claimsIdentityCollection.Count > 0)
		{
			result = claimsIdentityCollection[0];
		}
		return result;
	}

	protected virtual byte[] ExtractProofKey(IClaimsIdentity identity)
	{
		if (identity == null)
		{
			throw new ArgumentNullException("identity");
		}
		byte[] result = null;
		Claim singleClaim = identity.Claims.GetSingleClaim("prf");
		if (singleClaim != null)
		{
			ULS.SendTraceTag(3536865u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Verbose, "SPIdentityProofTokenHandler: Found Proof Key claim");
			result = DecryptProofKeyClaimValue(singleClaim.Value);
		}
		else
		{
			ULS.SendTraceTag(3536866u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.Unexpected, "SPIdentityProofTokenHandler: Couldn't find proof key claim in token.");
		}
		return result;
	}

	public override ClaimsIdentityCollection ValidateToken(SecurityToken token)
	{
		if (token == null)
		{
			throw new ArgumentNullException("token");
		}
		if (base.ContainingCollection == null)
		{
			throw new InvalidOperationException("Can't valiate tokens");
		}
		ClaimsIdentityCollection claimsIdentityCollection = null;
		if (!(token is SPIdentityProofToken sPIdentityProofToken))
		{
			claimsIdentityCollection = ValidateTokenBase(token);
		}
		else
		{
			if (sPIdentityProofToken.IdentityToken == null)
			{
				ULS.SendTraceTag(3536867u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.High, "SPIdentityProofTokenHandler: IdentityToken in IdentityProofToken is null.");
				throw new ArgumentException(null, "token");
			}
			if (sPIdentityProofToken.ProofToken == null)
			{
				ULS.SendTraceTag(3536896u, ULSCat.msoulscat_WSS_ApplicationAuthentication, ULSTraceLevel.High, "SPIdentityProofTokenHandler: ProofToken in IdentityProofToken is null.");
				throw new ArgumentException(null, "token");
			}
			Microsoft.IdentityModel.Tokens.SecurityTokenHandlerCollection securityTokenHandlerCollection = CreateSecurityTokenHandlerCollectionForProofToken();
			securityTokenHandlerCollection.ValidateToken(sPIdentityProofToken.ProofToken);
			securityTokenHandlerCollection = CreateSecurityTokenHandlerCollectionWithProofToken(sPIdentityProofToken.ProofToken);
			claimsIdentityCollection = securityTokenHandlerCollection.ValidateToken(sPIdentityProofToken.IdentityToken);
			foreach (IClaimsIdentity item in claimsIdentityCollection)
			{
				SetBootstrapToken(item, token);
			}
		}
		return claimsIdentityCollection;
	}

	private ClaimsIdentityCollection ValidateTokenBase(SecurityToken token)
	{
		if (token == null)
		{
			throw new ArgumentNullException("token");
		}
		ClaimsIdentityCollection claimsIdentityCollection = null;
		if (base.ContainingCollection != null)
		{
			return base.ContainingCollection.ValidateToken(token);
		}
		return base.ValidateToken(token);
	}

	private void SetBootstrapToken(IClaimsIdentity identity, SecurityToken token)
	{
		if (identity == null)
		{
			throw new ArgumentNullException("identity");
		}
		if (token == null)
		{
			throw new ArgumentNullException("token");
		}
		identity.BootstrapToken = token;
		if (identity.Actor != null)
		{
			SetBootstrapToken(identity.Actor, token);
		}
	}

	protected virtual byte[] DecryptProofKeyClaimValue(string proofKey)
	{
		if (string.IsNullOrWhiteSpace(proofKey))
		{
			throw new ArgumentNullException("proofKey");
		}
		if (m_ProofKeyEncryptingCredentials == null)
		{
			throw new InvalidOperationException("No Encrypting Credentials available.");
		}
		SPSymmetricKeyClaim sPSymmetricKeyClaim = SPSymmetricKeyClaim.Decrypt(proofKey, m_ProofKeyEncryptingCredentials);
		return sPSymmetricKeyClaim.SymmetricKey;
	}

	protected virtual SecurityToken OnReadToken(XmlReader reader)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		SecurityToken result = null;
		if (base.ContainingCollection != null)
		{
			result = base.ContainingCollection.ReadToken(reader);
		}
		else if (CanReadToken(reader))
		{
			result = ReadToken(reader);
		}
		return result;
	}

	public override string[] GetTokenTypeIdentifiers()
	{
		return new string[1] { "http://oauth.net/grant_type/jwt/1.0/identityAndProof" };
	}
}
