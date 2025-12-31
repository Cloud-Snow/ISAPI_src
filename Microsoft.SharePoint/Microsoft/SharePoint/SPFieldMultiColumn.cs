using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a multicolumn field type.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public abstract class SPFieldMultiColumn : SPField
{
	/// <summary>Gets the value type of the multicolumn field.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(SPFieldMultiColumnValue);

	/// <summary>Gets a preview value object for the field type.</summary>
	/// <returns>An object that represents the preview value object.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			SPFieldMultiColumnValue sPFieldMultiColumnValue = new SPFieldMultiColumnValue();
			sPFieldMultiColumnValue.Add(string.Format(CultureInfo.CurrentUICulture, SPResource.GetString("FieldPreviewValue"), new object[1] { base.Title }));
			return sPFieldMultiColumnValue;
		}
	}

	internal override bool IsMultiValued => true;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiColumn" /> class based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the fields.</param>
	/// <param name="fieldName">A string that specifies the field name.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPFieldMultiColumn(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiColumn" /> class based on the specified field collection, field type name, and field display name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the fields.</param>
	/// <param name="typeName">A string that specifies the type name of the field.</param>
	/// <param name="displayName">A string that specifies the display name of the field.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPFieldMultiColumn(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	/// <summary>Converts the specified field value into a field type value object.</summary>
	/// <returns>An object that repesents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new SPFieldMultiColumnValue(value);
	}

	/// <summary>Converts the field type value object into text for use in Display mode.</summary>
	/// <returns>A string that contains the converted value object.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		SPFieldMultiColumnValue sPFieldMultiColumnValue;
		if (value is SPFieldMultiColumnValue)
		{
			sPFieldMultiColumnValue = (SPFieldMultiColumnValue)value;
		}
		else
		{
			if (!(value is string))
			{
				throw new ArgumentException();
			}
			sPFieldMultiColumnValue = new SPFieldMultiColumnValue((string)value);
		}
		string value2 = ", ";
		StringBuilder stringBuilder = new StringBuilder(255);
		for (int i = 0; i < sPFieldMultiColumnValue.Count; i++)
		{
			string value3 = sPFieldMultiColumnValue[i];
			if (!string.IsNullOrEmpty(value3))
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(value2);
				}
				stringBuilder.Append(value3);
			}
		}
		return stringBuilder.ToString();
	}
}
