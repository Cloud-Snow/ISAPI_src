using System.Security.Cryptography.X509Certificates;

namespace Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;

internal class X509StoreWrapper : Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreWrapper
{
	private readonly X509Store store;

	public Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateCollectionWrapper Certificates => new Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509Certificate2CollectionWrapper(store.Certificates);

	internal X509StoreWrapper(X509Store store)
	{
		this.store = store;
	}

	public void Open(OpenFlags flags)
	{
		store.Open(flags);
	}

	public void Close()
	{
		store.Close();
	}

	public void Add(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper cert)
	{
		store.Add(cert.Certificate);
	}

	public void Remove(Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.ICertificateWrapper cert)
	{
		store.Remove(cert.Certificate);
	}
}
