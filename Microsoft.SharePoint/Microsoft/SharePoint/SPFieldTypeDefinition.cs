using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a field type definition.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldTypeDefinition
{
	private string m_typeName;

	private string m_typeDisplayName;

	private string m_typeShortDescription;

	private string m_baseRenderingTypeName;

	private string m_fieldTypeClass;

	private string m_fieldEditorUserControl;

	private string m_propertySchema;

	private int m_typeInfoFlag;

	/// <summary>Gets the internal name of the field type.</summary>
	/// <returns>A string that contains the internal name of the field type.</returns>
	public string TypeName => m_typeName;

	/// <summary>Gets the display name that is used to represent the field type in the user interface.</summary>
	/// <returns>A string that contains the display name of the field type.</returns>
	public string TypeDisplayName => m_typeDisplayName;

	/// <summary>Gets the description of the field type.</summary>
	/// <returns>A string that contains the description of the field type.</returns>
	public string TypeShortDescription => m_typeShortDescription;

	/// <summary>Gets the name of the field type on which rendering of the field type definition is based.</summary>
	/// <returns>A string that contains the name of the base field type.</returns>
	public string BaseRenderingTypeName => m_baseRenderingTypeName;

	/// <summary>Gets the full name of the class that defines the logic of the field type.</summary>
	/// <returns>A string that contains the full name of the class, for example, Microsoft.SharePoint.SPFieldText.</returns>
	public string FieldTypeClass => m_fieldTypeClass;

	/// <summary>Gets the server-relative path to the control to use as a field editor control for the field type.</summary>
	/// <returns>A string that contains the server-relative path to the .ascx file of the control, for example, /_controltemplates/LookupFieldEditor.ascx.</returns>
	public string FieldEditorUserControl => m_fieldEditorUserControl;

	/// <summary>Gets the property schema that includes the set of fields that define properties that are used for the field type.</summary>
	/// <returns>A string in Collaborative Application Markup Language (CAML) that contains a set of Field elements that define properties for the field type.</returns>
	public string PropertySchema => m_propertySchema;

	/// <summary>Gets a Boolean value that indicates whether the field type is sortable.</summary>
	/// <returns>true if the field type is sortable; otherwise, false.</returns>
	public bool Sortable
	{
		get
		{
			if ((m_typeInfoFlag & 1) == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field type can be filtered.</summary>
	/// <returns>true if the field can be filtered; otherwise, false.</returns>
	public bool Filterable
	{
		get
		{
			if ((m_typeInfoFlag & 2) == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether users can create fields of the field type.</summary>
	/// <returns>true if users can create fields of the field type; otherwise, false. </returns>
	public bool UserCreatable
	{
		get
		{
			if ((m_typeInfoFlag & 4) == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field type is displayed as an option on the Create Column page for lists.</summary>
	/// <returns>true if the field type is displayed as an option on the Create Column page; otherwise, false.</returns>
	public bool ShowOnListCreate
	{
		get
		{
			if ((m_typeInfoFlag & 8) == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field type is displayed as an option on the Create Column page for document libraries.</summary>
	/// <returns>true if the field type is displayed as an option on the Create Column page; otherwise, false.</returns>
	public bool ShowOnDocumentLibraryCreate
	{
		get
		{
			if ((m_typeInfoFlag & 0x10) == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field type is displayed as an option on the New Question page for surveys.</summary>
	/// <returns>true if the field type is displayed as an option on the New Question page; otherwise, false.</returns>
	public bool ShowOnSurveyCreate
	{
		get
		{
			if ((m_typeInfoFlag & 0x20) == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field type is displayed as an option on the New Site Column page.</summary>
	/// <returns>true if the field type is displayed as an option on the New Site Column page; otherwise, false.</returns>
	public bool ShowOnColumnTemplateCreate
	{
		get
		{
			if ((m_typeInfoFlag & 0x40) == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether a client application renders the field as its base type if the client application cannot determine how to properly render the field type.</summary>
	/// <returns>If the client application cannot properly render the custom field type, true for the client application to render the field as the default Windows SharePoint Services parent field type from which the field is derived; otherwise, false. The default value is false.</returns>
	public bool AllowBaseTypeRendering
	{
		get
		{
			if ((m_typeInfoFlag & 0x80) == 0)
			{
				return false;
			}
			return true;
		}
	}

	internal SPFieldTypeDefinition(string typeName, string typeDisplayName, string typeShortDescription, string baseRenderingTypeName, string fieldTypeClass, string fieldEditorUserControl, string propertySchema, int typeInfoFlag)
	{
		m_typeName = typeName;
		m_typeDisplayName = typeDisplayName;
		m_typeShortDescription = typeShortDescription;
		m_baseRenderingTypeName = baseRenderingTypeName;
		m_fieldTypeClass = fieldTypeClass;
		m_fieldEditorUserControl = fieldEditorUserControl;
		m_propertySchema = propertySchema;
		m_typeInfoFlag = typeInfoFlag;
	}
}
