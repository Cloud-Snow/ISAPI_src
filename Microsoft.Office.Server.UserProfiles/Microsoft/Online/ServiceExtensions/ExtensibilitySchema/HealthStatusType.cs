using System;
using System.CodeDom.Compiler;
using System.Xml.Serialization;

namespace Microsoft.Online.ServiceExtensions.ExtensibilitySchema;

[GeneratedCode("xsd", "4.0.30319.1")]
[Serializable]
[XmlType(Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
public enum HealthStatusType
{
	Full,
	Limited,
	Nonfunctional,
	Provisioning,
	Unavailable
}
