using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a Boolean field type. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldBoolean : SPField
{
	/// <summary>Gets the internal name of the field to which to jump in a branched survey when the Yes option of the Boolean field is selected.</summary>
	/// <returns>A string that contains the internal name of the field to which to jump.</returns>
	public string JumpToYesField
	{
		get
		{
			return GetFieldAttributeValue("JumpToYes");
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				SetFieldAttributeValue("JumpToYes", value);
			}
			else
			{
				RemoveFieldAttributeValue("JumpToYes");
			}
		}
	}

	/// <summary>Gets the internal name of the field to which to jump in a branched survey when the No option of the Boolean field is selected.</summary>
	/// <returns>A string that contains the internal name of the field to which to jump.</returns>
	public string JumpToNoField
	{
		get
		{
			return GetFieldAttributeValue("JumpToNo");
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				SetFieldAttributeValue("JumpToNo", value);
			}
			else
			{
				RemoveFieldAttributeValue("JumpToNo");
			}
		}
	}

	/// <summary>Gets the value type of the field when the field type has its own value type.  </summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(bool);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped => true;

	/// <summary>Gets the field type control that is used to render the field.  </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new BooleanField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.  </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileBooleanField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileBooleanField();

	/// <summary>Gets the default value object based on the field type.  </summary>
	/// <returns>An object that represents the default value object.</returns>
	public override object DefaultValueTyped
	{
		get
		{
			if ((string)base.DefaultValueTyped == "1")
			{
				return true;
			}
			return false;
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
			if (GetType() == typeof(SPFieldBoolean))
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldBoolean" /> class based on the specified field collection and field name.  </summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the parent field collection to which the field belongs. </param>
	/// <param name="fieldName">A string that contains the name of the field. </param>
	public SPFieldBoolean(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldBoolean" /> class based on the specified field collection, type name, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the field. </param>
	/// <param name="typeName">A string that represents the field type, for example, "Text" or "Url".  </param>
	/// <param name="displayName">A string that contains the display name of the new field.  </param>
	public SPFieldBoolean(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldBoolean(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	internal SPFieldBoolean(SPFieldCollection fields, int index, string typeName)
		: base(fields, index, typeName)
	{
	}

	/// <summary>Converts the specified value into a field type value object when the field type requires a complex data type that is different from the parent field type.</summary>
	/// <returns>An object that represents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.  </param>
	public override object GetFieldValue(string value)
	{
		return SPField.GetBoolValueFromString(value, base.Fields.Web.UICulture.LCID);
	}

	/// <summary>Returns the field value as plain text.  </summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object that represents the value to convert.  </param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		bool flag = false;
		flag = ((!(value is bool)) ? ((bool)GetFieldValue(value as string)) : ((bool)value));
		return GetFieldValueAsText(flag);
	}

	/// <summary>Returns the field value as plain text.   </summary>
	/// <param name="data">true if the field contains a Boolean value that represents true; otherwise, false.</param>
	public static string GetFieldValueAsText(bool data)
	{
		if (!data)
		{
			return SPResource.GetString(CultureInfo.CurrentUICulture, "YesNoFieldNo");
		}
		return SPResource.GetString(CultureInfo.CurrentUICulture, "YesNoFieldYes");
	}

	/// <summary>Returns the field value in HTML format in order to render the field value directly on the page.</summary>
	/// <returns>A string that contains the converted value object in HTML format. </returns>
	/// <param name="data">true if the field contains a Boolean value that represents true; otherwise, false.</param>
	public static string GetFieldValueAsHtml(bool data)
	{
		return SPHttpUtility.HtmlEncode(GetFieldValueAsText(data));
	}

	public override object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item == null || mode == SPControlMode.Invalid)
		{
			return string.Empty;
		}
		object obj;
		switch (mode)
		{
		case SPControlMode.Display:
		{
			string fieldValueAsHtml = GetFieldValueAsHtml(item[base.InternalName]);
			if (!string.IsNullOrEmpty(fieldValueAsHtml))
			{
				return fieldValueAsHtml;
			}
			return string.Empty;
		}
		default:
			obj = item[base.InternalName];
			break;
		case SPControlMode.New:
			obj = DefaultValueTyped;
			break;
		}
		object obj2 = obj;
		if (obj2 is bool)
		{
			if (!(bool)obj2)
			{
				return "0";
			}
			return "1";
		}
		if (!(bool)GetFieldValue(obj2 as string))
		{
			return "0";
		}
		return "1";
	}

	internal override int Compare(string lhs, string rhs, params object[] argsRest)
	{
		int num = 0;
		if (string.IsNullOrEmpty(lhs) || string.IsNullOrEmpty(rhs))
		{
			if (!string.IsNullOrEmpty(lhs))
			{
				return 1;
			}
			if (!string.IsNullOrEmpty(rhs))
			{
				return -1;
			}
			return 0;
		}
		bool flag = (bool)GetFieldValue(lhs);
		bool value = (bool)GetFieldValue(rhs);
		return flag.CompareTo(value);
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.Eq && op != SPDataCompOp.Neq && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}
}
