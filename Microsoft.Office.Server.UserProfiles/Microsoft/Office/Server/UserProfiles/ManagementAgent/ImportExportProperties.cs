using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Xml.Serialization;

namespace Microsoft.Office.Server.UserProfiles.ManagementAgent;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("System.Xml", "2.0.50727.3074")]
[Serializable]
[XmlType(Namespace = "http://microsoft.com/webservices/SharePointPortalServer/ProfileImportExportService")]
public class ImportExportProperties
{
	private string typeNameField;

	private string[] propertiesField;

	public string TypeName
	{
		get
		{
			return typeNameField;
		}
		set
		{
			typeNameField = value;
		}
	}

	public string[] Properties
	{
		get
		{
			return propertiesField;
		}
		set
		{
			propertiesField = value;
		}
	}
}
