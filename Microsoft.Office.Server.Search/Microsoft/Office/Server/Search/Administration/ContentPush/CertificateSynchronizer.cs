using System;
using System.Collections.Generic;
using System.Linq;
using System.Security;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;

namespace Microsoft.Office.Server.Search.Administration.ContentPush;

internal class CertificateSynchronizer
{
	private static readonly TimeSpan CertificateSyncTimeout = TimeSpan.FromDays(10.0);

	private readonly Microsoft.Office.Server.Search.Administration.ContentPush.Database db;

	private readonly Microsoft.Office.Server.Search.Administration.ContentPush.KeyStore keystore;

	private readonly Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateFactory certificateFactory;

	internal CertificateSynchronizer(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ISqlSessionWrapper sqlSession, Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreFactory keyStoreFactory, Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateFactory certificateFactory)
	{
		db = new Microsoft.Office.Server.Search.Administration.ContentPush.Database(sqlSession);
		keystore = new Microsoft.Office.Server.Search.Administration.ContentPush.KeyStore(keyStoreFactory.Create(), certificateFactory);
		this.certificateFactory = certificateFactory;
	}

	internal void Synchronize(string farmSecretName, SecureString certificatePassword)
	{
		SaveNewCertificatesToDatabase(farmSecretName, certificatePassword);
		UpdateKeystoreWithNewCertificatesFromDatabase(certificatePassword);
		DeleteDeprecatedCertificatesInKeystore();
	}

	internal bool NeedsSynchronization()
	{
		if (!UnsynchedThumbprints().Any() && !NewCertificates().Any())
		{
			return DeprecatedCertificates().Any();
		}
		return true;
	}

	internal void CreateCertificate(Guid tenant, string farmLabel)
	{
		db.CheckCertificateCreationLockForTenant(tenant, DateTime.UtcNow - CertificateSyncTimeout);
		Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper certificateWrapper = certificateFactory.IssueSelfSigned(tenant, farmLabel);
		db.InsertCertificate(tenant, certificateWrapper.Thumbprint);
		keystore.Store(certificateWrapper);
	}

	private void SaveNewCertificatesToDatabase(string farmSecretName, SecureString certificatePassword)
	{
		foreach (string item in UnsynchedThumbprints())
		{
			ULS.SendTraceTag(6651911u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Exporting content push encryption certificate with thumbprint {0} from keystore to database", item);
			byte[] cert = keystore.Export(item, certificatePassword);
			db.UpdateCertificate(item, cert, "farm:" + farmSecretName, string.Empty);
		}
	}

	private void UpdateKeystoreWithNewCertificatesFromDatabase(SecureString certificatePassword)
	{
		foreach (Microsoft.Office.Server.Search.Administration.ContentPush.DatabaseCertificate item in NewCertificates())
		{
			ULS.SendTraceTag(6651912u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Importing content push encryption certificate with thumbprint {0} from database to keystore", item.Thumbprint);
			keystore.Import(item.Certificate, certificatePassword);
		}
	}

	private void DeleteDeprecatedCertificatesInKeystore()
	{
		foreach (Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper item in DeprecatedCertificates())
		{
			ULS.SendTraceTag(6651913u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Deleting content push encryption certificate with thumbprint {0} from keystore (does not exist in database)", item.Thumbprint);
			keystore.Delete(item);
		}
	}

	private IList<string> UnsynchedThumbprints()
	{
		List<string> list = new List<string>();
		foreach (string item in db.GetThumbprintsMissingCertificate())
		{
			if (keystore.HasThumbprint(item))
			{
				list.Add(item);
			}
		}
		ULS.SendTraceTag(7124248u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push Encryption: Found {0} unsynced thumbprints (certificates originating here, but that doesn't exist in database)", list.Count);
		return list;
	}

	private IList<Microsoft.Office.Server.Search.Administration.ContentPush.DatabaseCertificate> NewCertificates()
	{
		List<Microsoft.Office.Server.Search.Administration.ContentPush.DatabaseCertificate> list = new List<Microsoft.Office.Server.Search.Administration.ContentPush.DatabaseCertificate>();
		foreach (Microsoft.Office.Server.Search.Administration.ContentPush.DatabaseCertificate certificate in db.GetCertificates())
		{
			if (!keystore.HasThumbprint(certificate.Thumbprint))
			{
				list.Add(certificate);
			}
		}
		ULS.SendTraceTag(7124249u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push Encryption: Found {0} unsynced certificates (certificates created by others that are not in our keystore)", list.Count);
		return list;
	}

	private IList<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper> DeprecatedCertificates()
	{
		List<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper> list = new List<Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper>();
		foreach (Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper certificate in keystore.GetCertificates())
		{
			if (!db.HasThumbprint(certificate.Thumbprint))
			{
				list.Add(certificate);
			}
		}
		ULS.SendTraceTag(7124250u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Content Push Encryption: Found {0} deprecated certificates (certificates in our keystore that are deleted in the database)", list.Count);
		return list;
	}
}
