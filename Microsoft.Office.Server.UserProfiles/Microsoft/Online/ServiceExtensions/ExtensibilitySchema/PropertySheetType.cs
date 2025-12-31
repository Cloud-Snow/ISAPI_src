using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Xml.Serialization;

namespace Microsoft.Online.ServiceExtensions.ExtensibilitySchema;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "4.0.30319.1")]
[Serializable]
[XmlType(Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
public class PropertySheetType
{
	private LocalizedTextId sheetTitleField;

	private PropertySheetPanelType[] propertySheetPanelField;

	public LocalizedTextId SheetTitle
	{
		get
		{
			return sheetTitleField;
		}
		set
		{
			sheetTitleField = value;
		}
	}

	[XmlElement("PropertySheetPanel")]
	public PropertySheetPanelType[] PropertySheetPanel
	{
		get
		{
			return propertySheetPanelField;
		}
		set
		{
			propertySheetPanelField = value;
		}
	}
}
