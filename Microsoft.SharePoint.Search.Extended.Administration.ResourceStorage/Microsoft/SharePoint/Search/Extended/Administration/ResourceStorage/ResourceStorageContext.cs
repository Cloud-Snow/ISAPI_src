using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ResourceStorageContext
{
	private const string RESOURCESTORE_URI = "ResourceStoreUri";

	public ResourceStore ResourceStore { get; private set; }

	public ResourceStorageContext()
	{
		Uri uri = new Uri(new AdminConfiguration().Configuration.AppSettings.Settings["ResourceStoreUri"].Value);
		ResourceStore = new ResourceStoreImpl(new ResourceStoreConnectionInfo(uri.Host, uri.Port));
	}

	public ResourceStorageContext(Uri resourceStoreUri)
	{
		ResourceStore = new ResourceStoreImpl(new ResourceStoreConnectionInfo(resourceStoreUri.Host, resourceStoreUri.Port));
	}

	internal ResourceStorageContext(string uri)
		: this(new UriBuilder(uri).Uri)
	{
	}
}
