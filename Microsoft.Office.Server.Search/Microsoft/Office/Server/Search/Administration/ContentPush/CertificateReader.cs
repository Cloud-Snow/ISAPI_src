using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;

namespace Microsoft.Office.Server.Search.Administration.ContentPush;

internal class CertificateReader
{
	private readonly Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreFactory keyStoreFactory;

	internal CertificateReader(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreFactory keyStoreFactory)
	{
		this.keyStoreFactory = keyStoreFactory;
	}

	internal IEnumerable<byte[]> ExportCertificates(string farmLabel, Guid tenant)
	{
		List<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper> source = GetCertificatesForTenant(farmLabel, tenant).ToList();
		if (!source.Any())
		{
			source = GetCertificatesForFarm(farmLabel).ToList();
		}
		return source.Select((Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper x) => x.Export(X509ContentType.Cert, null));
	}

	internal IList<X509Certificate2> GetRawCertificatesForFarm(string farmLabel)
	{
		return (from cert in GetCertificatesForFarm(farmLabel)
			select cert.Certificate).ToList();
	}

	private IEnumerable<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper> GetCertificatesForFarm(string farmLabel)
	{
		return GetCertificatesForTenant(farmLabel, Guid.Empty);
	}

	private IEnumerable<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper> GetCertificatesForTenant(string farmLabel, Guid tenant)
	{
		string wantedSubject = Microsoft.Office.Server.Search.Administration.ContentPush.CertificateNaming.GenerateSubject(tenant, farmLabel);
		Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreWrapper keyStoreWrapper = keyStoreFactory.Create();
		keyStoreWrapper.Open(OpenFlags.ReadOnly);
		try
		{
			return keyStoreWrapper.Certificates.Where((Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper cert) => Microsoft.Office.Server.Search.Administration.ContentPush.CertificateNaming.IsOurCertificate(cert) && Microsoft.Office.Server.Search.Administration.ContentPush.CertificateNaming.SubjectsEquals(wantedSubject, cert.Subject));
		}
		finally
		{
			keyStoreWrapper.Close();
		}
	}
}
