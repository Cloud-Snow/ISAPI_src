using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a rating scale field that is used in surveys. </summary>
[ClientCallableType(Name = "FieldRatingScale", ServerTypeId = "{66D84FDD-BDB2-4e21-BED0-67F3EAB33DE4}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldRatingScale : SPFieldMultiChoice
{
	/// <summary>Gets or sets the start number for the rating scale. </summary>
	/// <returns>A 32-bit integer that contains the number to display.</returns>
	[ClientCallable]
	public int GridStartNumber
	{
		get
		{
			return Convert.ToInt32(GetFieldAttributeValue("GridStartNum"));
		}
		set
		{
			SetFieldAttributeValue("GridStartNum", value.ToString());
		}
	}

	/// <summary>Gets or sets the end number for the rating scale. </summary>
	/// <returns>A 32-bit integer that contains the number to display.</returns>
	[ClientCallable]
	public int GridEndNumber
	{
		get
		{
			return Convert.ToInt32(GetFieldAttributeValue("GridEndNum"));
		}
		set
		{
			SetFieldAttributeValue("GridEndNum", value.ToString());
		}
	}

	/// <summary>Gets the number of options for each subordinate question from which users can choose in the rating scale field.</summary>
	/// <returns>A 32-bit integer that indicates the number of options for each subordinate question.</returns>
	[ClientCallable]
	public int RangeCount
	{
		get
		{
			if (!string.IsNullOrEmpty(GridNAOptionText))
			{
				return GridEndNumber - GridStartNumber + 2;
			}
			return GridEndNumber - GridStartNumber + 1;
		}
	}

	/// <summary>Gets or sets the text to display for low ratings. </summary>
	/// <returns>A string that contains the text to display.</returns>
	[ClientCallable]
	public string GridTextRangeLow
	{
		get
		{
			return GetFieldAttributeValue("GridTxtRng1");
		}
		set
		{
			SetFieldAttributeValue("GridTxtRng1", value);
		}
	}

	/// <summary>Gets or sets the text to display for average ratings. </summary>
	/// <returns>A string that contains the text to display.</returns>
	[ClientCallable]
	public string GridTextRangeAverage
	{
		get
		{
			return GetFieldAttributeValue("GridTxtRng2");
		}
		set
		{
			SetFieldAttributeValue("GridTxtRng2", value);
		}
	}

	/// <summary>Gets or sets the text to display for high ratings. </summary>
	/// <returns>A string that contains the text to display.</returns>
	[ClientCallable]
	public string GridTextRangeHigh
	{
		get
		{
			return GetFieldAttributeValue("GridTxtRng3");
		}
		set
		{
			SetFieldAttributeValue("GridTxtRng3", value);
		}
	}

	/// <summary>Gets or sets the text to display for the Not Applicable (N/A) option. </summary>
	/// <returns>A string that contains the text to display.</returns>
	[ClientCallable]
	public string GridNAOptionText
	{
		get
		{
			return GetFieldAttributeValue("GridNATxt");
		}
		set
		{
			SetFieldAttributeValue("GridNATxt", value);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the rating-scale field can be sorted. </summary>
	/// <returns>true if the field can be sorted; otherwise, false.</returns>
	public override bool Sortable => false;

	/// <summary>Gets a Boolean value that indicates whether the rating-scale field can be filtered. </summary>
	/// <returns>true if the field can be filtered; otherwise, false.</returns>
	public override bool Filterable => false;

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(SPFieldRatingScaleValue);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes, when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			if (base.Choices.Count > 0)
			{
				SPFieldRatingScaleValue sPFieldRatingScaleValue = new SPFieldRatingScaleValue();
				sPFieldRatingScaleValue.Add(base.Choices[0], GridStartNumber);
				return sPFieldRatingScaleValue;
			}
			return null;
		}
	}

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new RatingScaleField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	internal SPFieldRatingScale(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	/// <summary>Converts the specified value into a field type value object when a field type requires a complex data type that is different from the parent field type.</summary>
	/// <returns>An object that represents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		return new SPFieldRatingScaleValue(value);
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
		return value.ToString();
	}
}
