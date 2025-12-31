using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[Guid("4F1B7C41-242B-4375-9683-AC496E448B98")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPTrustedRootAuthority : SPPersistedObject
{
	[Persisted]
	private byte[] m_CertificateRawData;

	private X509Certificate2 m_Certificate;

	public X509Certificate2 Certificate
	{
		get
		{
			return m_Certificate;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			if (value.HasPrivateKey)
			{
				throw new ArgumentException(SPResource.GetString("Cert_CertificatePrivateKeyNotAllowed"), "value");
			}
			m_Certificate = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SPTrustedRootAuthority()
	{
	}

	internal SPTrustedRootAuthority(string name, SPTrustedRootAuthorityManager parent, X509Certificate2 certificate)
		: base(name, parent)
	{
		if (certificate == null)
		{
			throw new ArgumentNullException("certificate");
		}
		if (certificate.HasPrivateKey)
		{
			throw new ArgumentException(SPResource.GetString("Cert_CertificatePrivateKeyNotAllowed"), "certificate");
		}
		m_CertificateRawData = certificate.RawData;
		m_Certificate = certificate;
		base.Status = SPObjectStatus.Online;
	}

	public override void Update()
	{
		if (m_Certificate != null)
		{
			m_CertificateRawData = m_Certificate.RawData;
		}
		base.Update();
	}

	protected override void OnDeserialization()
	{
		base.OnDeserialization();
		m_Certificate = new X509Certificate2(m_CertificateRawData);
	}
}
