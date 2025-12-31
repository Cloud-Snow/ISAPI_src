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
public class PropertySheetDataType
{
	private PropertySheetType companySettingsPropertySheetField;

	private PropertySheetType userSettingsPropertySheetField;

	public PropertySheetType CompanySettingsPropertySheet
	{
		get
		{
			return companySettingsPropertySheetField;
		}
		set
		{
			companySettingsPropertySheetField = value;
		}
	}

	public PropertySheetType UserSettingsPropertySheet
	{
		get
		{
			return userSettingsPropertySheetField;
		}
		set
		{
			userSettingsPropertySheetField = value;
		}
	}
}
