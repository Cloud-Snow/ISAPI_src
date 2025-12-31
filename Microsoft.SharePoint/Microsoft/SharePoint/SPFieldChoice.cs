using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a choice field. </summary>
[ClientCallableType(Name = "FieldChoice", ServerTypeId = "a0b73943-fabc-47d3-b2c8-ec41b1216b1d")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldChoice : SPFieldMultiChoice
{
	private bool m_bChoiceJumpToInited;

	private StringCollection m_choicesJumpTo = new StringCollection();

	private Dictionary<string, object> m_fieldSchema;

	/// <summary>Gets the value type of the field when the field type has its own value type.    </summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(string);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			object defaultValueTyped = DefaultValueTyped;
			if (defaultValueTyped != null && defaultValueTyped is string)
			{
				return defaultValueTyped;
			}
			if (base.Choices.Count > 0)
			{
				return base.Choices[0];
			}
			return null;
		}
	}

	internal override bool IsMultiValued => false;

	/// <summary>Gets the field type control that is used to render the field.    </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl;
			switch (EditFormat)
			{
			case SPChoiceFormatType.RadioButtons:
				baseFieldControl = new RadioButtonChoiceField();
				break;
			case SPChoiceFormatType.Dropdown:
				baseFieldControl = new DropDownChoiceField();
				break;
			default:
				return null;
			}
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.    </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileChoiceField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileChoiceField();

	/// <summary>Determines whether to display the choice field as radio buttons or as a drop-down list. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChoiceFormatType" /> value that specifies the type of format.</returns>
	[ClientCallable]
	public SPChoiceFormatType EditFormat
	{
		get
		{
			string fieldAttributeValue = GetFieldAttributeValue("Format", 16);
			if (fieldAttributeValue != null && fieldAttributeValue != string.Empty)
			{
				return (SPChoiceFormatType)Enum.Parse(SPChoiceFormatType.Dropdown.GetType(), fieldAttributeValue);
			}
			return SPChoiceFormatType.Dropdown;
		}
		set
		{
			SetFieldAttributeValue("Format", Convert.ToString(value));
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the field can be sorted. </summary>
	/// <returns>true if the field can be sorted; otherwise, false.</returns>
	public override bool Sortable => GetFieldAttributeValue("Sortable", 34) != "FALSE";

	/// <summary>Gets the internal field names of the possible survey questions that a user can jump to when responding to a choice question.</summary>
	/// <returns>A System.Collections.Specialized.StringCollection in which each string contains the internal name of a field that corresponds to a possible survey question. An entry at index i in this collection corresponds to the question to branch to for the choice at index i in the choices collection.</returns>
	public StringCollection ChoicesJumpTo
	{
		get
		{
			InitChoiceJumpToCollection();
			return m_choicesJumpTo;
		}
	}

	/// <summary>Gets or sets the survey question to jump to in a choice question that allows the user to fill in a response.</summary>
	/// <returns>A string that contains the internal name of the survey question to jump to when the fill-in choice is selected.</returns>
	public string FillinChoiceJumpTo
	{
		get
		{
			return GetFieldAttributeValue("JumpToFillinChoice");
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				SetFieldAttributeValue("JumpToFillinChoice", value);
			}
			else
			{
				RemoveFieldAttributeValue("JumpToFillinChoice");
			}
		}
	}

	public override string JSLink
	{
		get
		{
			string jSLink = base.JSLink;
			if (!string.IsNullOrEmpty(jSLink))
			{
				return jSLink;
			}
			if (GetType() == typeof(SPFieldChoice))
			{
				return "clienttemplates.js";
			}
			return string.Empty;
		}
		set
		{
			base.JSLink = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldChoice" /> class based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the parent field collection to which the field belongs. </param>
	/// <param name="fieldName">A string that contains the name of the field. </param>
	public SPFieldChoice(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldChoice" /> class based on the specified field collection, type name, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the field. </param>
	/// <param name="typeName">A string that represents the field type, for example, "Text" or "Url".  </param>
	/// <param name="displayName">A string that contains the display name of the new field.  </param>
	public SPFieldChoice(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldChoice(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	public void AddChoiceJumpTo(string choice)
	{
		m_choicesJumpTo.Add(choice);
	}

	public void RemoveChoiceJumpTo(string choice)
	{
		m_choicesJumpTo.Remove(choice);
	}

	private void InitChoiceJumpToCollection()
	{
		if (m_bChoiceJumpToInited)
		{
			return;
		}
		if (base.NodeChoices == null)
		{
			InitFieldNodes();
		}
		if (base.NodeChoices == null)
		{
			base.NodeChoices = base.Node.OwnerDocument.CreateElement("CHOICES");
			base.Node.AppendChild(base.NodeChoices);
			m_bChoiceJumpToInited = true;
			return;
		}
		XmlNodeList childNodes = base.NodeChoices.ChildNodes;
		for (int i = 0; i < childNodes.Count; i++)
		{
			XmlAttribute xmlAttribute = ((childNodes.Item(i).Attributes != null) ? childNodes.Item(i).Attributes["JumpTo"] : null);
			if (xmlAttribute != null)
			{
				m_choicesJumpTo.Add(xmlAttribute.Value.Trim());
			}
			else
			{
				m_choicesJumpTo.Add(null);
			}
		}
		m_bChoiceJumpToInited = true;
	}

	/// <summary>Updates the database with changes that are made to the field.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected override void UpdateInternal()
	{
		InitChoiceCollection();
		InitChoiceJumpToCollection();
		base.NodeChoices.RemoveAll();
		int num = 0;
		StringEnumerator enumerator = base.Choices.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				XmlNode xmlNode = base.Node.OwnerDocument.CreateElement("CHOICE");
				xmlNode.InnerText = current;
				if (m_choicesJumpTo.Count > num && !string.IsNullOrEmpty(m_choicesJumpTo[num]))
				{
					XmlAttribute xmlAttribute = base.Node.OwnerDocument.CreateAttribute("JumpTo");
					xmlAttribute.Value = m_choicesJumpTo[num];
					xmlNode.Attributes.Append(xmlAttribute);
				}
				base.NodeChoices.AppendChild(xmlNode);
				num++;
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
	}

	/// <summary>Converts the specified value into a field type value object when a field type requires a complex data type that is different from the parent field type.</summary>
	/// <returns>An object that represents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.</param>
	public override object GetFieldValue(string value)
	{
		return value;
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.Eq && op != SPDataCompOp.Neq && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}

	public override Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (m_fieldSchema == null)
		{
			m_fieldSchema = base.GetJsonClientFormFieldSchema(mode);
			m_fieldSchema["Choices"] = base.Choices;
			m_fieldSchema["FormatType"] = EditFormat;
		}
		return m_fieldSchema;
	}

	public override string RenderFieldValueAsJson(object value)
	{
		return null;
	}
}
