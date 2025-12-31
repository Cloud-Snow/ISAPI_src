using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that contains a single line of text. </summary>
[ClientCallableType(Name = "FieldText", ServerTypeId = "{47CBA3A7-3327-4fa1-AC10-73A7A182FE05}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldText : SPField
{
	private Dictionary<string, object> m_fieldSchema;

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(string);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped => string.Format(CultureInfo.CurrentUICulture, SPResource.GetString(CultureInfo.CurrentCulture, "FieldPreviewValue"), new object[1] { base.Title });

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = (base.HasExternalDataSource ? new TextField() : (GetFieldBoolValue("ShowAddressBookButton", 9) ? new AttendeeField() : ((string.IsNullOrEmpty(GetFieldAttributeValue("ID", 1)) || !(base.Id == SPBuiltInFieldId.ContentType) || !(GetFieldAttributeValue("Type") == "Choice")) ? ((BaseFieldControl)new TextField()) : ((BaseFieldControl)new DropDownChoiceField()))));
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets or sets the maximum number of differences that Windows SharePoint Services allows between wiki page versions before it changes to a quicker differencing algorithm to prevent slow page loading.</summary>
	/// <returns>A 32-bit integer that specifies the maximum number of differences between page versions.</returns>
	public int DifferencingLimit
	{
		get
		{
			string fieldAttributeValue = GetFieldAttributeValue("DifferencingLimit");
			if (fieldAttributeValue == null)
			{
				return 1500;
			}
			return Convert.ToInt32(fieldAttributeValue, CultureInfo.InvariantCulture);
		}
		set
		{
			if (value > 5000)
			{
				value = 5000;
			}
			SetFieldAttributeValue("DifferencingLimit", Convert.ToString(value, CultureInfo.InvariantCulture));
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileTextField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileTextField();

	/// <summary>Gets or sets the maximum number of characters that can be typed in the field. </summary>
	/// <returns>A 32-bit integer that specifies the maximum number of characters.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxValue, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MinValue, Value = 1)]
	[ClientCallable]
	public int MaxLength
	{
		get
		{
			int result = 255;
			string text = null;
			if (!base.HasExternalDataSource)
			{
				text = GetFieldAttributeValue("MaxLength");
			}
			if (!string.IsNullOrEmpty(text))
			{
				int num;
				try
				{
					num = int.Parse(text);
				}
				catch
				{
					num = 255;
				}
				result = num;
			}
			return result;
		}
		set
		{
			if (value < 1 || value > 255)
			{
				throw new ArgumentOutOfRangeException();
			}
			SetFieldAttributeValue("MaxLength", Convert.ToString(value));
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
			if (GetType() == typeof(SPFieldText))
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldText" /> class based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the text field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldText(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldText" /> class based on the specified field collection, type name, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the text field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.Text.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the new field.</param>
	public SPFieldText(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldText(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	internal SPFieldText(SPFieldCollection fields, int index, string typeName)
		: base(fields, index, typeName)
	{
	}

	internal override int Compare(string lhs, string rhs, params object[] argsRest)
	{
		CultureInfo collationCultureInfo = base.Fields.Web.RegionalSettings.CollationCultureInfo;
		return string.Compare(lhs, rhs, ignoreCase: true, collationCultureInfo);
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.Eq && op != SPDataCompOp.Neq && op != SPDataCompOp.Gt && op != SPDataCompOp.Lt && op != SPDataCompOp.Geq && op != SPDataCompOp.Leq && op != SPDataCompOp.BeginsWith && op != SPDataCompOp.Contains && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}

	internal override void CheckRequiredValue(string value)
	{
		if (!string.IsNullOrEmpty(value))
		{
			value = value.Trim();
		}
		base.CheckRequiredValue(value);
	}

	public override Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (m_fieldSchema == null)
		{
			m_fieldSchema = base.GetJsonClientFormFieldSchema(mode);
			m_fieldSchema["MaxLength"] = MaxLength;
		}
		return m_fieldSchema;
	}
}
