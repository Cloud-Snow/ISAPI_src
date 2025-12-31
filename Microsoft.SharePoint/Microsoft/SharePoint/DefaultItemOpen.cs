using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies whether to use a rich client application or the browser to open a list item.</summary>
[SubsetCallableType]
public enum DefaultItemOpen
{
	/// <summary>Open the item in a client application.</summary>
	PreferClient,
	/// <summary>Open the item in the browser.</summary>
	Browser
}
