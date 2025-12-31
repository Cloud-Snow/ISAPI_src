using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that contains URL values. </summary>
[ClientCallableType(Name = "FieldUrl", ServerTypeId = "{B1AE9217-E0B0-4e34-9604-BD2462647EE9}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldUrl : SPField
{
	private const string defaultProtocol = "http://";

	private Dictionary<string, object> m_fieldSchema;

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(SPFieldUrlValue);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue();
			sPFieldUrlValue.Description = SPResource.GetString(CultureInfo.CurrentCulture, "LinkFieldPreviewValueLinkDescription");
			sPFieldUrlValue.Url = SPResource.GetString(CultureInfo.CurrentCulture, "LinkFieldPreviewValueLinkUrl");
			return sPFieldUrlValue;
		}
	}

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new UrlField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileUrlField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileUrlField();

	/// <summary>Gets or sets a value that determines whether the field is displayed as an image or as a hyperlink. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPUrlFieldFormatType" /> value that specifies the type of format.</returns>
	[ClientCallable]
	public SPUrlFieldFormatType DisplayFormat
	{
		get
		{
			SPUrlFieldFormatType result = SPUrlFieldFormatType.Hyperlink;
			if (!base.HasExternalDataSource)
			{
				string fieldAttributeValue = GetFieldAttributeValue("Format", 16);
				if (!string.IsNullOrEmpty(fieldAttributeValue))
				{
					result = (SPUrlFieldFormatType)Enum.Parse(SPUrlFieldFormatType.Hyperlink.GetType(), fieldAttributeValue);
				}
			}
			return result;
		}
		set
		{
			SetFieldAttributeValue("Format", Convert.ToString(value));
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the URL field can be filtered. </summary>
	/// <returns>true if the field can be filtered; otherwise, false.</returns>
	public override bool Filterable => false;

	/// <summary>Gets the default value object based on the field type.</summary>
	/// <returns>An object that represents the default value object.</returns>
	public override object DefaultValueTyped
	{
		get
		{
			if (string.IsNullOrEmpty(DefaultValue))
			{
				return null;
			}
			string fieldAttributeValue = GetFieldAttributeValue("DefaultURLDesc");
			if (string.IsNullOrEmpty(fieldAttributeValue))
			{
				return new SPFieldUrlValue(DefaultValue);
			}
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue();
			sPFieldUrlValue.Url = DefaultValue;
			sPFieldUrlValue.Description = GetFieldAttributeValue("DefaultURLDesc");
			return sPFieldUrlValue;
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
			if (GetType() == typeof(SPFieldUrl))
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldUrl" /> class based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the URL field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldUrl(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	internal SPFieldUrl(SPFieldCollection fields, int index, string typeName)
		: base(fields, index, typeName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldUrl" /> class based on the specified field collection, type name, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the URL field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.URL.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the new field.</param>
	public SPFieldUrl(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldUrl(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	/// <summary>Converts the specified value into a field type value object when the field type requires a complex data type that is different from the parent field type.</summary>
	/// <returns>An object that represents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new SPFieldUrlValue(value);
	}

	/// <summary>Converts the field value object into a validated serialized string.</summary>
	/// <returns>A string that serializes the value object.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public override string GetValidatedString(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		SPFieldUrlValue validatedUrlValue = GetValidatedUrlValue(value);
		if (validatedUrlValue != null)
		{
			return validatedUrlValue.ToString();
		}
		return string.Empty;
	}

	/// <summary>Returns the field value as plain text.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		SPFieldUrlValue validatedUrlValue = GetValidatedUrlValue(value);
		if (validatedUrlValue != null)
		{
			return validatedUrlValue.Url + ", " + validatedUrlValue.Description;
		}
		return string.Empty;
	}

	/// <summary>Returns the field value in HTML format in order to render the field value directly on the page.</summary>
	/// <returns>A string that contains the converted value object in HTML format.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public override string GetFieldValueAsHtml(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		SPFieldUrlValue validatedUrlValue = GetValidatedUrlValue(value);
		if (validatedUrlValue != null)
		{
			return "<a href=\"" + SPHttpUtility.HtmlUrlAttributeEncode(validatedUrlValue.Url) + "\">" + SPHttpUtility.HtmlEncode(validatedUrlValue.Description) + "</a>";
		}
		return string.Empty;
	}

	private SPFieldUrlValue GetValidatedUrlValue(object value)
	{
		SPFieldUrlValue sPFieldUrlValue;
		if (value is string)
		{
			sPFieldUrlValue = new SPFieldUrlValue((string)value);
		}
		else
		{
			if (!(value is SPFieldUrlValue))
			{
				throw new ArgumentNullException();
			}
			sPFieldUrlValue = (SPFieldUrlValue)value;
		}
		string text = sPFieldUrlValue.Url;
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		if (text.StartsWith("\\\\") || text.StartsWith("//"))
		{
			text = "file:" + text;
		}
		if (text.StartsWith("file:"))
		{
			text = text.Replace("\\", "/");
		}
		sPFieldUrlValue.Url = text;
		if (!SPUrlUtility.IsProtocolAllowed(text, allowRelativeUrl: false) && !text.StartsWith("/"))
		{
			throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "InvalidUrl", text));
		}
		return sPFieldUrlValue;
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.Eq && op != SPDataCompOp.Neq && op != SPDataCompOp.Gt && op != SPDataCompOp.Lt && op != SPDataCompOp.Geq && op != SPDataCompOp.Leq && op != SPDataCompOp.BeginsWith && op != SPDataCompOp.Contains && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}

	public override object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item == null || mode == SPControlMode.Invalid)
		{
			return string.Empty;
		}
		object obj = null;
		obj = ((mode != SPControlMode.Display && mode != SPControlMode.Edit) ? DefaultValueTyped : item[base.InternalName]);
		if (obj != null)
		{
			return obj.ToString();
		}
		return string.Empty;
	}

	public override Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (m_fieldSchema == null)
		{
			m_fieldSchema = base.GetJsonClientFormFieldSchema(mode);
			m_fieldSchema["DisplayFormat"] = DisplayFormat;
		}
		return m_fieldSchema;
	}

	public override object ValidateAndParseValue(SPListItem item, string value)
	{
		CheckRequiredValue(value);
		SPFieldUrlValue validatedUrlValue;
		try
		{
			validatedUrlValue = GetValidatedUrlValue(value);
		}
		catch (Exception ex)
		{
			throw new SPFieldValidationException(ex.Message);
		}
		if (validatedUrlValue == null || string.IsNullOrEmpty(validatedUrlValue.Url) || string.Compare(validatedUrlValue.Url, "http://", StringComparison.OrdinalIgnoreCase) == 0)
		{
			if (base.Required)
			{
				throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "MissingRequiredField"));
			}
			return null;
		}
		return validatedUrlValue;
	}
}
