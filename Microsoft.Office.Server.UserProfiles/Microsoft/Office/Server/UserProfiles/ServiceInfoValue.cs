using System;
using System.Xml.Serialization;
using Microsoft.Online.ServiceExtensions.ExtensibilitySchema;

namespace Microsoft.Office.Server.UserProfiles;

[Serializable]
[XmlRoot(ElementName = "ServiceInfoValue", IsNullable = false)]
public class ServiceInfoValue
{
	[XmlElement(Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
	public ServiceExtension ServiceExtension { get; set; }

	[XmlAttribute(AttributeName = "ServiceInstance")]
	public string ServiceInstance { get; set; }

	[XmlIgnore]
	public bool ServiceInstanceSpecified { get; set; }

	[XmlAttribute(AttributeName = "Version")]
	public int Version { get; set; }

	[XmlIgnore]
	public bool VersionSpecified { get; set; }
}
