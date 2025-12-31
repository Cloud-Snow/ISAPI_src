using System.Security.Cryptography.X509Certificates;

namespace Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers;

internal class X509KeyStoreFactory : Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreFactory
{
	private const StoreName storeName = StoreName.My;

	private readonly StoreLocation storeLocation = StoreLocation.CurrentUser;

	public X509KeyStoreFactory(StoreLocation storeLocation)
	{
		this.storeLocation = storeLocation;
	}

	public Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.IKeyStoreWrapper Create()
	{
		X509Store store = new X509Store(StoreName.My, storeLocation);
		return new Microsoft.Office.Server.Search.Administration.ContentPush.Wrappers.X509StoreWrapper(store);
	}
}
