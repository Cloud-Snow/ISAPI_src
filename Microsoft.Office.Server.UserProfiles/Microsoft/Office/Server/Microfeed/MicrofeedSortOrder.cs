using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedSortOrder", ServerTypeId = "7A0B3D4B-78A3-4548-AB56-1B5E3728CEEB")]
public enum MicrofeedSortOrder
{
	ModifiedTime,
	CreatedTime
}
