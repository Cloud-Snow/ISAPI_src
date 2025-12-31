using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that contains a recurrence pattern in a Calendar list.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldRecurrence : SPField
{
	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(bool);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped => false;

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new RecurrenceField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileRecurrenceField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileRecurrenceField();

	/// <summary>Gets the default value object based on the field type.</summary>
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldRecurrence" /> class.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the recurrence field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldRecurrence(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	internal SPFieldRecurrence(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		bool flag = false;
		flag = ((!(value is bool)) ? SPField.GetBoolValueFromString(value as string, base.Fields.Web.UICulture.LCID) : ((bool)value));
		return SPFieldBoolean.GetFieldValueAsText(flag);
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
