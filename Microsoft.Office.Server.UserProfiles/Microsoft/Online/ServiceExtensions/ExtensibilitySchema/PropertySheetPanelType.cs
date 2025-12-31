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
public class PropertySheetPanelType
{
	private LocalizedTextId titleField;

	private LocalizedTextId descriptionField;

	private string categoryListIdentifierField;

	private FieldSetType[] fieldSetField;

	private ContentReferenceType resourceContentField;

	private ContentReferenceType communityContentField;

	public LocalizedTextId Title
	{
		get
		{
			return titleField;
		}
		set
		{
			titleField = value;
		}
	}

	public LocalizedTextId Description
	{
		get
		{
			return descriptionField;
		}
		set
		{
			descriptionField = value;
		}
	}

	public string CategoryListIdentifier
	{
		get
		{
			return categoryListIdentifierField;
		}
		set
		{
			categoryListIdentifierField = value;
		}
	}

	[XmlElement("FieldSet")]
	public FieldSetType[] FieldSet
	{
		get
		{
			return fieldSetField;
		}
		set
		{
			fieldSetField = value;
		}
	}

	public ContentReferenceType ResourceContent
	{
		get
		{
			return resourceContentField;
		}
		set
		{
			resourceContentField = value;
		}
	}

	public ContentReferenceType CommunityContent
	{
		get
		{
			return communityContentField;
		}
		set
		{
			communityContentField = value;
		}
	}
}
