using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

[ComVisible(true)]
[Guid("09A5C94B-B504-4f5c-8982-17309AF25BA8")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IResourceStoreCOM
{
	bool InitDefault();

	bool InitUri(string uri);

	bool Upload(string resourcePath, byte[] data);

	byte[] Download(string resourcePath);

	bool Delete(string resourcePath);

	int Exists(string resourcePath);

	long GetTimeStamp(string resourcePath);

	string GetErrorMessage();

	string ListResourcesXML(string resourcePath);
}
