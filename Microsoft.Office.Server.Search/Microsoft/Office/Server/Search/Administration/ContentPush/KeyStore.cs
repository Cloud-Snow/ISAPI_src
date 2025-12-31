using System;
using System.Collections.Generic;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;

namespace Microsoft.Office.Server.Search.Administration.ContentPush;

internal class KeyStore
{
	private readonly Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreWrapper keystore;

	private readonly Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateFactory certificateFactory;

	internal KeyStore(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreWrapper keystore, Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateFactory certificateFactory)
	{
		if (keystore == null)
		{
			throw new ArgumentNullException("keystore");
		}
		if (certificateFactory == null)
		{
			throw new ArgumentNullException("certificateFactory");
		}
		this.keystore = keystore;
		this.certificateFactory = certificateFactory;
	}

	internal bool HasThumbprint(string thumbprint)
	{
		return GetCertificate(thumbprint) != null;
	}

	internal IEnumerable<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper> GetCertificates()
	{
		List<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper> list = new List<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper>();
		keystore.Open(OpenFlags.ReadOnly);
		try
		{
			foreach (Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper certificate in keystore.Certificates)
			{
				if (Microsoft.Office.Server.Search.Administration.ContentPush.CertificateNaming.IsOurCertificate(certificate))
				{
					list.Add(certificate);
				}
			}
			return list;
		}
		finally
		{
			keystore.Close();
		}
	}

	private Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper GetCertificate(string thumbprint)
	{
		keystore.Open(OpenFlags.ReadOnly);
		try
		{
			foreach (Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper certificate in keystore.Certificates)
			{
				if (certificate.Thumbprint != null && certificate.Thumbprint.Equals(thumbprint))
				{
					return certificate;
				}
			}
		}
		finally
		{
			keystore.Close();
		}
		return null;
	}

	internal void Delete(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper cert)
	{
		keystore.Open(OpenFlags.ReadWrite);
		try
		{
			keystore.Remove(cert);
		}
		finally
		{
			keystore.Close();
		}
	}

	internal void Store(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper cert)
	{
		keystore.Open(OpenFlags.ReadWrite);
		try
		{
			keystore.Remove(cert);
			keystore.Add(cert);
		}
		finally
		{
			keystore.Close();
		}
	}

	internal void Import(byte[] certificate, SecureString certificatePassword)
	{
		Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper certificateWrapper = certificateFactory.Import(certificate, certificatePassword);
		if (certificateWrapper == null)
		{
			throw new CryptographicException("Failed to import certificate");
		}
		keystore.Open(OpenFlags.ReadWrite);
		try
		{
			keystore.Add(certificateWrapper);
		}
		finally
		{
			keystore.Close();
		}
	}

	internal byte[] Export(string thumbprint, SecureString certificatePassword)
	{
		return GetCertificate(thumbprint)?.Export(X509ContentType.Pfx, certificatePassword);
	}
}
