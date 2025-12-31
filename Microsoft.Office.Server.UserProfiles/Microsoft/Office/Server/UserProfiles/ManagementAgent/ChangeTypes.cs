using System;
using System.CodeDom.Compiler;
using System.Xml.Serialization;

namespace Microsoft.Office.Server.UserProfiles.ManagementAgent;

[Flags]
[GeneratedCode("System.Xml", "2.0.50727.3074")]
[Serializable]
[XmlType(Namespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService")]
public enum ChangeTypes
{
	None = 1,
	Add = 2,
	Modify = 4,
	Delete = 8,
	Metadata = 0x10,
	All = 0x20
}
