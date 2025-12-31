using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Claims;

[Guid("5F98BA6B-DCB3-4117-A98B-279D9E294903")]
[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPTrustedProviderBase : SPPersistedObject, IAccessProvider
{
	private const string ContextIdTemplate = "@{tenantid}";

	private const string ContextIdTemplateWildCard = "@*";

	[Persisted]
	private byte[] m_SigningCertificateRawData;

	[Persisted]
	private byte[][] m_AdditionalCertificatesRawData;

	[Persisted]
	private string[] m_AutomaticallyRegisteredTrustedRootAuthoritiesRawData;

	[Persisted]
	private string m_Description;

	[Persisted]
	private Uri m_MetadataEndPoint;

	[Persisted]
	private string m_RegisteredIssuerName;

	[Persisted]
	private bool m_SkipIssuerIntegirtyValidationOnUpdate;

	[Persisted]
	private Uri m_AuthorizationEndPoint;

	[Persisted]
	private Uri m_EndSessionEndPoint;

	private X509Certificate2 m_SigningCertificate;

	private X509Certificate2Collection m_AdditionalSigningCertificates;

	private List<string> m_AutomaticallyRegisteredTrustedRootAuthorities;

	public string Description
	{
		get
		{
			return m_Description;
		}
		set
		{
			m_Description = value;
		}
	}

	public X509Certificate2 SigningCertificate
	{
		get
		{
			return GetSigningCertificate();
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			SetSigningCertificate(value);
		}
	}

	public SPX509Certificate2ReadOnlyCollection AdditionalSigningCertificates => GetAdditionalSigningCertificates();

	public Uri MetadataEndPoint
	{
		get
		{
			return m_MetadataEndPoint;
		}
		set
		{
			ValidateMetadataEndPoint(value);
			if (value != m_MetadataEndPoint)
			{
				m_MetadataEndPoint = value;
				UpdateFromMetadataFeed(isFirstTime: true);
			}
			else
			{
				m_MetadataEndPoint = value;
			}
		}
	}

	public virtual string RegisteredIssuerName
	{
		get
		{
			return m_RegisteredIssuerName;
		}
		internal set
		{
			m_RegisteredIssuerName = value;
		}
	}

	public bool IsAutomaticallyUpdated => null != m_MetadataEndPoint;

	internal bool SkipIssuerIntegrityValidationOnUpdate
	{
		get
		{
			return m_SkipIssuerIntegirtyValidationOnUpdate;
		}
		set
		{
			m_SkipIssuerIntegirtyValidationOnUpdate = value;
		}
	}

	protected Uri AuthorizationEndPoint => m_AuthorizationEndPoint;

	protected Uri EndSessionEndPoint => m_EndSessionEndPoint;

	private List<string> AutomaticallyRegisteredTrustedRootAuthorities
	{
		get
		{
			if (m_AutomaticallyRegisteredTrustedRootAuthorities == null)
			{
				m_AutomaticallyRegisteredTrustedRootAuthorities = new List<string>();
			}
			return m_AutomaticallyRegisteredTrustedRootAuthorities;
		}
		set
		{
			m_AutomaticallyRegisteredTrustedRootAuthorities = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SPTrustedProviderBase()
	{
	}

	public SPTrustedProviderBase(SPPersistedObject parent, string name, string description)
		: this(parent, name, description, isLocalIssuer: false)
	{
	}

	protected internal SPTrustedProviderBase(SPPersistedObject parent, string name, string description, bool isLocalIssuer)
		: base(name, parent)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (!SPOriginalIssuers.IsValidIssuerIdentifier(name))
		{
			throw new ArgumentException(SPResource.GetString("InvalidOriginalIssuerIdentifierArgument"), "name");
		}
		if (!isLocalIssuer && name.Equals("SharePoint"))
		{
			throw new ArgumentException(SPResource.GetString("InvalidOriginalIssuerIdentifierArgument"), "name");
		}
		m_Description = description;
	}

	public SPTrustedProviderBase(SPPersistedObject parent, string name, string description, X509Certificate2 certificate)
		: this(parent, name, description, certificate, null, null)
	{
	}

	public SPTrustedProviderBase(SPPersistedObject parent, string name, string description, Uri metadataEndPoint)
		: this(parent, name, description, null, metadataEndPoint, null)
	{
	}

	internal SPTrustedProviderBase(SPPersistedObject parent, string name, string description, Uri metadataEndPoint, SPSecurityTokenServiceMetadataDocument metadataDocument)
		: this(parent, name, description, null, metadataEndPoint, metadataDocument)
	{
	}

	private SPTrustedProviderBase(SPPersistedObject parent, string name, string description, X509Certificate2 certificate, Uri metadataEndPoint, SPSecurityTokenServiceMetadataDocument metadataDocument)
		: base(name, parent)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (certificate == null && null == metadataEndPoint)
		{
			ULS.SendTraceTag(1381274u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: Neither Certificate nor metadataEndPoint were supplied.");
			throw new ArgumentException(null, "certificate");
		}
		if (certificate != null && null != metadataEndPoint)
		{
			ULS.SendTraceTag(1381275u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: Both Certificate and metadataEndPoint were supplied.");
			throw new ArgumentException(null, "certificate");
		}
		if (null == metadataEndPoint && metadataDocument != null)
		{
			ULS.SendTraceTag(1381276u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: No metadata endpoint supplied but a document is supplied.");
			throw new ArgumentException(null, "metadataDocument");
		}
		if (!SPOriginalIssuers.IsValidIssuerIdentifier(name))
		{
			throw new ArgumentException(SPResource.GetString("InvalidOriginalIssuerIdentifierArgument"), "name");
		}
		if (name.Equals("SharePoint"))
		{
			throw new ArgumentException(SPResource.GetString("InvalidOriginalIssuerIdentifierArgument"), "name");
		}
		if (certificate != null)
		{
			ValidatePublicCertificate(certificate);
			m_SigningCertificateRawData = certificate.RawData;
			m_SigningCertificate = certificate;
		}
		else
		{
			if (!(null != metadataEndPoint))
			{
				throw new InvalidOperationException(SPResource.GetString(CultureInfo.InvariantCulture, "CertificateOrMetadataEndPointMustBeSet"));
			}
			ValidateMetadataEndPoint(metadataEndPoint);
			m_MetadataEndPoint = metadataEndPoint;
			UpdateFromMetadataFeed(isFirstTime: true);
		}
		m_Description = description;
	}

	private void ValidateMetadataEndPoint(Uri metadataEndPoint)
	{
		if (null == metadataEndPoint)
		{
			throw new ArgumentNullException("metadataEndPoint");
		}
		if (!metadataEndPoint.IsAbsoluteUri)
		{
			throw new ArgumentException(null, "metadataEndPoint");
		}
	}

	private static void ValidatePublicCertificate(X509Certificate2 certificate)
	{
		if (certificate == null)
		{
			throw new ArgumentNullException("certificate");
		}
		if (certificate.HasPrivateKey)
		{
			throw new ArgumentException(SPResource.GetString("Cert_CertificatePrivateKeyNotAllowed"));
		}
	}

	private static bool TryValidatePublicCertificate(X509Certificate2 certificate)
	{
		try
		{
			ValidatePublicCertificate(certificate);
			return true;
		}
		catch (ArgumentNullException)
		{
			return false;
		}
		catch (ArgumentException)
		{
			return false;
		}
	}

	protected override void OnDeserialization()
	{
		base.OnDeserialization();
		m_SigningCertificate = new X509Certificate2(m_SigningCertificateRawData);
		m_AdditionalSigningCertificates = new X509Certificate2Collection();
		if (m_AdditionalCertificatesRawData != null)
		{
			byte[][] additionalCertificatesRawData = m_AdditionalCertificatesRawData;
			foreach (byte[] rawData in additionalCertificatesRawData)
			{
				m_AdditionalSigningCertificates.Add(new X509Certificate2(rawData));
			}
		}
		if (m_AutomaticallyRegisteredTrustedRootAuthoritiesRawData != null)
		{
			AutomaticallyRegisteredTrustedRootAuthorities = new List<string>(m_AutomaticallyRegisteredTrustedRootAuthoritiesRawData);
		}
	}

	protected internal virtual SPX509Certificate2ReadOnlyCollection GetAdditionalSigningCertificates()
	{
		if (m_AdditionalSigningCertificates == null)
		{
			m_AdditionalSigningCertificates = new X509Certificate2Collection();
		}
		return new SPX509Certificate2ReadOnlyCollection(m_AdditionalSigningCertificates);
	}

	protected internal virtual X509Certificate2 GetSigningCertificate()
	{
		return m_SigningCertificate;
	}

	protected internal virtual void SetSigningCertificate(X509Certificate2 signingCertificate)
	{
		if (signingCertificate == null)
		{
			throw new ArgumentNullException("signingCertificate");
		}
		if (IsAutomaticallyUpdated)
		{
			m_MetadataEndPoint = null;
			if (m_AdditionalSigningCertificates != null)
			{
				m_AdditionalSigningCertificates.Clear();
			}
		}
		ValidatePublicCertificate(signingCertificate);
		m_SigningCertificate = signingCertificate;
	}

	public override void Update()
	{
		if (m_SigningCertificate != null)
		{
			m_SigningCertificateRawData = m_SigningCertificate.RawData;
		}
		if (m_AdditionalSigningCertificates != null)
		{
			m_AdditionalCertificatesRawData = new byte[m_AdditionalSigningCertificates.Count][];
			int num = 0;
			X509Certificate2Enumerator enumerator = m_AdditionalSigningCertificates.GetEnumerator();
			while (enumerator.MoveNext())
			{
				X509Certificate2 current = enumerator.Current;
				m_AdditionalCertificatesRawData[num++] = current.RawData;
			}
		}
		if (IsAutomaticallyUpdated)
		{
			SPRefreshTrustedSecurityTokenServiceMetadataJobDefinition.EnsureJob();
		}
		if (m_AutomaticallyRegisteredTrustedRootAuthorities != null)
		{
			m_AutomaticallyRegisteredTrustedRootAuthoritiesRawData = AutomaticallyRegisteredTrustedRootAuthorities.ToArray();
		}
		base.Update();
	}

	public override void Delete()
	{
		ClearAutomaticallyRegisteredTrustedRootAuthorities();
		base.Delete();
	}

	internal static bool IssuerNameMatches(string issuerName, string pattern)
	{
		if (string.IsNullOrEmpty(issuerName) || string.IsNullOrEmpty(pattern))
		{
			return true;
		}
		return SPTrustedIssuerComparer.MatchesWildCardAnyWhere(issuerName, pattern);
	}

	internal virtual void UpdateFromMetadataFeed(bool isFirstTime = false)
	{
		if (!IsAutomaticallyUpdated)
		{
			throw new InvalidOperationException(SPResource.GetString(CultureInfo.InvariantCulture, "ProviderIsNotAutomaticallyUpdated"));
		}
		SPSecurityTokenServiceMetadataDocument sPSecurityTokenServiceMetadataDocument = SPSecurityTokenServiceMetadataClient.DownloadMetadata(MetadataEndPoint);
		if (sPSecurityTokenServiceMetadataDocument.Keys.Count == 0)
		{
			ULS.SendTraceTag(1381277u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPTrustedAccessProvider: Document contains no keys.");
			return;
		}
		if (isFirstTime)
		{
			RegisteredIssuerName = CreateIssuerFromMetadataDocument(sPSecurityTokenServiceMetadataDocument);
		}
		else if (!SkipIssuerIntegrityValidationOnUpdate && !string.Equals(RegisteredIssuerName, CreateIssuerFromMetadataDocument(sPSecurityTokenServiceMetadataDocument), StringComparison.Ordinal))
		{
			ULS.SendTraceTag(1381278u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPTrustedAccessProvider: Registered Issuer Name is different from the one in the document. Will skip updating from metdata document. Registered Issuer:'{0}', Document's Issuer:'{1}'.", RegisteredIssuerName, sPSecurityTokenServiceMetadataDocument.Issuer);
			return;
		}
		m_AuthorizationEndPoint = sPSecurityTokenServiceMetadataDocument.AuthorizationUri;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.UseEnhancedJwtPipeline))
		{
			ULS.SendTraceTag(7210647u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "SPTrustedAccessProvider: Setting the EndSessionEndPoint. RegisteredIssuer: '{0}', EndSessionUri: '{1}'.", RegisteredIssuerName, sPSecurityTokenServiceMetadataDocument.EndSessionUri);
			m_EndSessionEndPoint = sPSecurityTokenServiceMetadataDocument.EndSessionUri;
		}
		else
		{
			ULS.SendTraceTag(7210648u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "SPTrustedAccessProvider: Setting the EndSessionEndPoint to null. RegisteredIssuer: '{0}'.", RegisteredIssuerName);
			m_EndSessionEndPoint = null;
		}
		bool flag = false;
		foreach (SPSecurityTokenServiceMetadataKey key in sPSecurityTokenServiceMetadataDocument.Keys)
		{
			byte[] rawData = Convert.FromBase64String(key.KeyValue.Value);
			X509Certificate2 x509Certificate = new X509Certificate2(rawData);
			if (TryValidatePublicCertificate(x509Certificate))
			{
				if (!Enum.TryParse<SPSecurityTokenServiceMetadataKeyUsage>(key.Usage, ignoreCase: true, out var result))
				{
					ULS.SendTraceTag(1676615u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPTrustedAccessProvider: Key Usage's unexpected value[{0}].", key.Usage);
				}
				else if (result == SPSecurityTokenServiceMetadataKeyUsage.Signing)
				{
					if (!flag)
					{
						ULS.SendTraceTag(1877086u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: Certificate with subject '{0}' will be the primary signing certificate for Trusted Security Token service with name '{1}'.", x509Certificate.Subject, base.Name);
						m_SigningCertificate = x509Certificate;
						flag = true;
						m_AdditionalSigningCertificates = new X509Certificate2Collection();
						ClearAutomaticallyRegisteredTrustedRootAuthorities();
					}
					else
					{
						ULS.SendTraceTag(1877087u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: Certificate with subject '{0}' will be added to signing certificates for Trusted Security Token service with name '{1}'.", x509Certificate.Subject, base.Name);
						m_AdditionalSigningCertificates.Add(x509Certificate);
					}
					ProvisionCertificateInTrustedAuthorities(x509Certificate);
				}
			}
			else
			{
				ULS.SendTraceTag(1877088u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPTrustedAccessProvider: Certificate with subject '{0}' contains private key, it won't be allowed as a signing certificate for Trusted Security Token service with name '{1}'.", x509Certificate.Subject, base.Name);
			}
		}
		if (!flag)
		{
			ULS.SendTraceTag(1381279u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPTrustedAccessProvider: No valid certificate is found in the document, nothing updated.");
		}
	}

	private string CreateIssuerFromMetadataDocument(SPSecurityTokenServiceMetadataDocument document)
	{
		if (document == null)
		{
			throw new ArgumentNullException("document");
		}
		string text = document.Issuer;
		if (string.IsNullOrWhiteSpace(text))
		{
			ULS.SendTraceTag(2360640u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "SPTrustedAccessProvider: Issuer name is empty for Trusted Access Provider '{0}'. Defaulting to ServiceName@* wildcard format. This doesn't indicate a problem if the document belongs to a trust broker", base.Name);
			if (string.IsNullOrWhiteSpace(document.ServiceName))
			{
				ULS.SendTraceTag(2360641u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPTrustedAccessProvider: ServiceName in metadata document is empty for Trusted Access Provider '{0}'", base.Name);
				throw new InvalidOperationException(SPResource.GetString(CultureInfo.InvariantCulture, "ServiceNameIsNotAvailableInMetadataDocument"));
			}
			text = document.ServiceName + "@*";
		}
		ULS.SendTraceTag(2487949u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: Created Issuer: '{0}' for Trusted Provider: '{1}'", text, base.Name);
		return text;
	}

	private void ClearAutomaticallyRegisteredTrustedRootAuthorities()
	{
		ULS.SendTraceTag(1877089u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: Clearing any previously registered Trusted Root Authorities.");
		SPTrustedRootAuthorityManager localOrThrow = SPTrustedRootAuthorityManager.LocalOrThrow;
		foreach (string automaticallyRegisteredTrustedRootAuthority in AutomaticallyRegisteredTrustedRootAuthorities)
		{
			SPTrustedRootAuthority sPTrustedRootAuthority = localOrThrow.RootAuthorities[automaticallyRegisteredTrustedRootAuthority];
			if (null == sPTrustedRootAuthority)
			{
				ULS.SendTraceTag(1877090u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPTrustedAccessProvider: No Trusted Root Authority found with name '{0}'. It means it's manually deleted. This might break ServerToServer Authentication.", automaticallyRegisteredTrustedRootAuthority);
			}
			else
			{
				sPTrustedRootAuthority.Delete();
				ULS.SendTraceTag(1877091u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "SPTrustedAccessProvider: Trusted Root Authority with name '{0}' is deleted.", automaticallyRegisteredTrustedRootAuthority);
			}
		}
		AutomaticallyRegisteredTrustedRootAuthorities = new List<string>();
		m_AutomaticallyRegisteredTrustedRootAuthoritiesRawData = new string[0];
	}

	private void ProvisionCertificateInTrustedAuthorities(X509Certificate2 certificate)
	{
		string text = base.Name + "_" + Guid.NewGuid().ToString();
		SPTrustedRootAuthorityManager localOrThrow = SPTrustedRootAuthorityManager.LocalOrThrow;
		SPTrustedRootAuthority sPTrustedRootAuthority = new SPTrustedRootAuthority(text, localOrThrow, certificate);
		sPTrustedRootAuthority.Update();
		AutomaticallyRegisteredTrustedRootAuthorities.Add(text);
	}
}
