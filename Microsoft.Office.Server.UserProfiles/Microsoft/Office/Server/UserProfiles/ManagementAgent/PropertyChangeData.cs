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
public class PropertyChangeData
{
	private string nameField;

	private ChangeTypes changeTypeField;

	private object[] valuesField;

	public string Name
	{
		get
		{
			return nameField;
		}
		set
		{
			nameField = value;
		}
	}

	public ChangeTypes ChangeType
	{
		get
		{
			return changeTypeField;
		}
		set
		{
			changeTypeField = value;
		}
	}

	public object[] Values
	{
		get
		{
			return valuesField;
		}
		set
		{
			valuesField = value;
		}
	}
}
