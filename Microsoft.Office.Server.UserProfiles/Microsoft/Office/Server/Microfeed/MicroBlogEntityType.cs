using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(ServerTypeId = "E50FDB68-A7F6-411C-8DC7-99CBFA0356A1", ValueObject = true)]
[Flags]
public enum MicroBlogEntityType
{
	None = 0,
	User = 1,
	Document = 2,
	Site = 8,
	Tag = 0x10
}
