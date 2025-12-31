using System;

namespace Microsoft.SharePoint.Client;

[Flags]
public enum RenderListDataOptions
{
	None = 0,
	ContextInfo = 1,
	ListData = 2,
	ListSchema = 4,
	MenuView = 8
}
