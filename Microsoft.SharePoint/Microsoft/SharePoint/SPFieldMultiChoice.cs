using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a choice field that allows multiple values. </summary>
[ClientCallableType(Name = "FieldMultiChoice", ServerTypeId = "{284C160F-3783-4344-A471-80E032719F26}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldMultiChoice : SPField
{
	private bool m_bChoiceInited;

	private XmlNode m_NodeChoices;

	private StringCollection m_choices = new StringCollection();

	private string m_mappings;

	private string m_mappingsLocalized;

	private string m_listSeparator = ", ";

	private Dictionary<string, object> m_fieldSchema;

	/// <summary>Used in derived classes to get or set the XML that defines the choices. </summary>
	/// <returns>A System.Xml.XmlNode object that specifies the XML that defines the choices.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	protected XmlNode NodeChoices
	{
		get
		{
			return m_NodeChoices;
		}
		set
		{
			m_NodeChoices = value;
		}
	}

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(SPFieldMultiChoiceValue);

	/// <summary>Gets a preview value of field data for a design time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue();
			if (Choices.Count > 0)
			{
				int num = Math.Min(3, Choices.Count);
				for (int i = 0; i < num; i++)
				{
					sPFieldMultiChoiceValue.Add(Choices[i]);
				}
			}
			return sPFieldMultiChoiceValue;
		}
	}

	internal override bool IsMultiValued => true;

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new CheckBoxChoiceField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileMultiChoiceField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileMultiChoiceField();

	/// <summary>Gets or sets a Boolean value that determines whether a text box for typing an alternative value is provided for the multichoice field. </summary>
	/// <returns>true if a text box is provided; otherwise, false.</returns>
	[ClientCallable]
	public bool FillInChoice
	{
		get
		{
			return GetFieldBoolValue("FillInChoice");
		}
		set
		{
			SetFieldBoolValue("FillInChoice", value);
		}
	}

	/// <summary>Gets the choices that are used in the multichoice field. </summary>
	/// <returns>A System.Collections.Specialized.StringCollection object that represents the choices.</returns>
	public StringCollection Choices
	{
		get
		{
			InitChoiceCollection();
			return m_choices;
		}
	}

	[ClientCallable(Name = "Choices")]
	internal string[] MultiChoices
	{
		get
		{
			StringCollection choices = Choices;
			string[] array = new string[choices.Count];
			choices.CopyTo(array, 0);
			return array;
		}
		set
		{
			StringCollection stringCollection = new StringCollection();
			if (value != null)
			{
				stringCollection.AddRange(value);
			}
			UpdateChoiceCollection(stringCollection);
		}
	}

	[ClientCallableConstraint(FixedId = "MappingsXML", Type = ClientCallableConstraintType.Custom, Value = "MUST be NULL or XML that is valid according to the schema for MAPPINGDEFINITION specified in [MS-WSSCAML], 2.3.2.12.1.")]
	[ClientCallable]
	public string Mappings
	{
		get
		{
			if (m_mappings == null)
			{
				XmlNodeList childNodes = base.Node.ChildNodes;
				for (int i = 0; i < childNodes.Count; i++)
				{
					if (childNodes.Item(i).Name == "MAPPINGS")
					{
						m_mappings = childNodes.Item(i).OuterXml;
						break;
					}
				}
			}
			return m_mappings;
		}
	}

	internal string MappingsLocalized
	{
		get
		{
			if (m_mappingsLocalized == null)
			{
				XmlNodeList childNodes = base.NodeLocalized.ChildNodes;
				for (int i = 0; i < childNodes.Count; i++)
				{
					if (childNodes.Item(i).Name == "MAPPINGS")
					{
						m_mappingsLocalized = childNodes.Item(i).OuterXml;
						break;
					}
				}
			}
			return m_mappingsLocalized;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the multichoice field can be sorted. </summary>
	/// <returns>true if the field can be sorted; otherwise, false.</returns>
	public override bool Sortable => false;

	public override string JSLink
	{
		get
		{
			string jSLink = base.JSLink;
			if (!string.IsNullOrEmpty(jSLink))
			{
				return jSLink;
			}
			if (GetType() == typeof(SPFieldMultiChoice))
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

	internal SPFieldMultiChoice(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiChoice" /> class that is based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the multichoice field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldMultiChoice(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiChoice" /> class that is based on the specified field collection, type name, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the computed field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.MultiChoice.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the new field.</param>
	public SPFieldMultiChoice(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	public void AddChoice(string choice)
	{
		m_choices.Add(choice);
	}

	public void RemoveChoice(string choice)
	{
		m_choices.Remove(choice);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void InitFieldNodes()
	{
		XmlNodeList childNodes = base.Node.ChildNodes;
		for (int i = 0; i < childNodes.Count; i++)
		{
			if (childNodes.Item(i).Name == "CHOICES")
			{
				NodeChoices = childNodes.Item(i);
				break;
			}
		}
	}

	/// <summary>Used in derived classes to change the way that elements and attributes are read from the XML that defines choices.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected void InitChoiceCollection()
	{
		if (m_bChoiceInited)
		{
			return;
		}
		if (NodeChoices == null)
		{
			InitFieldNodes();
		}
		if (NodeChoices == null)
		{
			NodeChoices = base.Node.OwnerDocument.CreateElement("CHOICES");
			base.Node.AppendChild(NodeChoices);
			m_bChoiceInited = true;
			return;
		}
		XmlNodeList childNodes = NodeChoices.ChildNodes;
		for (int i = 0; i < childNodes.Count; i++)
		{
			string innerText = childNodes.Item(i).InnerText;
			m_choices.Add(SPUtility.GetLocalizedString(innerText.Trim(), "core", base.Fields.Web.Language));
		}
		m_bChoiceInited = true;
	}

	internal void UpdateChoiceCollection(StringCollection choices)
	{
		if (NodeChoices == null)
		{
			InitFieldNodes();
		}
		if (NodeChoices == null)
		{
			NodeChoices = base.Node.OwnerDocument.CreateElement("CHOICES");
			base.Node.AppendChild(NodeChoices);
		}
		else
		{
			NodeChoices.RemoveAll();
		}
		m_choices = choices;
		for (int i = 0; i < m_choices.Count; i++)
		{
			XmlNode xmlNode = base.Node.OwnerDocument.CreateElement("CHOICE");
			xmlNode.InnerText = m_choices[i].Trim();
			NodeChoices.AppendChild(xmlNode);
		}
		m_bChoiceInited = true;
	}

	/// <summary>Updates the database with changes that are made to the field. In a derived class, override this method if you change the value of the <see cref="P:Microsoft.SharePoint.SPFieldMultiChoice.NodeChoices" /> property.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected virtual void UpdateInternal()
	{
		InitChoiceCollection();
		NodeChoices.RemoveAll();
		StringEnumerator enumerator = m_choices.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				XmlNode xmlNode = base.Node.OwnerDocument.CreateElement("CHOICE");
				xmlNode.InnerText = current;
				NodeChoices.AppendChild(xmlNode);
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

	/// <summary>Updates the database with changes made to the field. </summary>
	public override void Update()
	{
		UpdateInternal();
		base.Update();
	}

	/// <summary>When a field type requires a complex data type that is different from the parent field type, this method is used to convert the specified value into a field type value object.</summary>
	/// <returns>An object  that represents the field type value object.</returns>
	/// <param name="value">A string that is converted into a field type value object.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new SPFieldMultiChoiceValue(value);
	}

	/// <summary>Returns the field value as plain text.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object  that represents the value to be converted.</param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = value as SPFieldMultiChoiceValue;
		if (sPFieldMultiChoiceValue == null)
		{
			sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue((string)value);
		}
		StringBuilder stringBuilder = new StringBuilder(255);
		for (int i = 0; i < sPFieldMultiChoiceValue.Count; i++)
		{
			string value2 = sPFieldMultiChoiceValue[i];
			if (!string.IsNullOrEmpty(value2))
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(m_listSeparator);
				}
				stringBuilder.Append(value2);
			}
		}
		return stringBuilder.ToString();
	}

	public override string GetFieldValueAsHtml(object value)
	{
		if (base.IsXLVWPRendering)
		{
			return GetFieldValueAsText(value);
		}
		return base.GetFieldValueAsHtml(value);
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.IsNull)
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
			m_fieldSchema["FillInChoice"] = FillInChoice;
			m_fieldSchema["MultiChoices"] = MultiChoices;
		}
		return m_fieldSchema;
	}

	public override object ValidateAndParseValue(SPListItem item, string value)
	{
		CheckRequiredValue(value);
		if (SPUtility.InvalidLengthForDocumentLibrary(base.ParentList, value))
		{
			throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "InputLengthGreaterThanMaxLength", 255L));
		}
		return ParseValue(item, value);
	}

	public override object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item == null || mode == SPControlMode.Invalid)
		{
			return string.Empty;
		}
		m_listSeparator = "; ";
		object obj = null;
		obj = mode switch
		{
			SPControlMode.Display => GetFieldValueAsText(item[base.InternalName]), 
			SPControlMode.Edit => item[base.InternalName], 
			_ => DefaultValueTyped, 
		};
		if (obj != null)
		{
			return obj;
		}
		return string.Empty;
	}

	public override string RenderFieldValueAsJson(object value)
	{
		if (value == null)
		{
			return JSonString(string.Empty);
		}
		SPFieldMultiChoiceValue sPFieldMultiChoiceValue = value as SPFieldMultiChoiceValue;
		if (sPFieldMultiChoiceValue == null)
		{
			sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue((string)value);
		}
		bool flag = true;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("[");
		for (int i = 0; i < sPFieldMultiChoiceValue.Count; i++)
		{
			string text = sPFieldMultiChoiceValue[i];
			if (!string.IsNullOrEmpty(text))
			{
				if (stringBuilder.Length > 0 && !flag)
				{
					stringBuilder.Append(",");
				}
				stringBuilder.Append(JSonString(text));
				flag = false;
			}
		}
		stringBuilder.Append("]");
		return stringBuilder.ToString();
	}
}
