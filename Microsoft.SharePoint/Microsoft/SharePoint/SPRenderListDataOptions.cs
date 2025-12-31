using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(ServerTypeId = "e63bb8d3-d1fa-4987-9661-dcbe25d46935", ValueObject = true, Name = "RenderListDataOptions")]
[Flags]
internal enum SPRenderListDataOptions
{
	None = 0,
	ContextInfo = 1,
	ListData = 2,
	ListSchema = 4,
	MenuView = 8
}
