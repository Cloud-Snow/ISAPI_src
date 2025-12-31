using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(ServerTypeId = "597A7B21-048C-4DC6-B0E7-025D7B03BB23", ValueObject = true)]
internal enum IdentifierEncoding
{
	CacheEncoding,
	UserEncoding
}
