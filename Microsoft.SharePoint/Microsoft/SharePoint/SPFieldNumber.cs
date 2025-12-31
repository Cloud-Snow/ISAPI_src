using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that contains numbers. </summary>
[ClientCallableType(Name = "FieldNumber", ServerTypeId = "{E32D2A19-D2A8-428c-B056-EA71EDE547CE}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldNumber : SPField
{
	private Dictionary<string, object> m_fieldSchema;

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(double);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data that is associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped
	{
		get
		{
			if (DefaultValueTyped != null)
			{
				return DefaultValueTyped;
			}
			if (base.Type == SPFieldType.Integer)
			{
				return 0;
			}
			return DisplayFormat switch
			{
				SPNumberFormatTypes.NoDecimal => 1234.0, 
				SPNumberFormatTypes.OneDecimal => 1234.5, 
				SPNumberFormatTypes.TwoDecimals => 1234.56, 
				SPNumberFormatTypes.ThreeDecimals => 1234.567, 
				SPNumberFormatTypes.FourDecimals => 1234.5678, 
				SPNumberFormatTypes.FiveDecimals => 1234.56789, 
				_ => 1234.56, 
			};
		}
	}

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new NumberField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileNumberField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileNumberField();

	/// <summary>Gets or sets the Input Method Editor (IME) mode bias to use for the field. The IME enables the conversion of keystrokes between languages when one writing system has more characters than can be encoded for the given keyboard.</summary>
	/// <returns>A string that specifies the mode.</returns>
	public override string IMEMode => "inactive";

	/// <summary>Gets or sets the number of decimal places to use when displaying the field. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPNumberFormatTypes" /> value that specifies the number of decimals.</returns>
	public SPNumberFormatTypes DisplayFormat
	{
		get
		{
			if (base.HasExternalDataSource)
			{
				return SPNumberFormatTypes.Automatic;
			}
			if (!GetFieldIntValue("Decimals", out var outInt) || outInt < -1 || outInt > 5)
			{
				return SPNumberFormatTypes.Automatic;
			}
			return (SPNumberFormatTypes)outInt;
		}
		set
		{
			if (value <= SPNumberFormatTypes.Automatic || value > SPNumberFormatTypes.FiveDecimals)
			{
				RemoveFieldAttributeValue("Decimals");
			}
			else
			{
				SetFieldIntValue("Decimals", (int)value);
			}
		}
	}

	/// <summary>Gets or sets a minimum value for the field. </summary>
	/// <returns>A double-precision floating-point number that specifies a minimum value.</returns>
	[ClientCallable]
	public double MinimumValue
	{
		get
		{
			double dblValue = double.MinValue;
			if (!base.HasExternalDataSource && !SPGlobal.GetNamedDoubleItem(base.Node, "Min", out dblValue))
			{
				dblValue = double.MinValue;
			}
			return dblValue;
		}
		set
		{
			if (value == double.MinValue)
			{
				base.Node.Attributes.RemoveNamedItem("Min");
				return;
			}
			if (value > MaximumValue)
			{
				throw new ArgumentOutOfRangeException();
			}
			SPGlobal.SetNamedDoubleItem(base.Node.OwnerDocument, base.Node, "Min", value);
		}
	}

	/// <summary>Gets or sets a maximum value for the field. </summary>
	/// <returns>A double-precision floating-point number that specifies a maximum value.</returns>
	[ClientCallable]
	public double MaximumValue
	{
		get
		{
			double dblValue = double.MaxValue;
			if (!base.HasExternalDataSource && !SPGlobal.GetNamedDoubleItem(base.Node, "Max", out dblValue))
			{
				dblValue = double.MaxValue;
			}
			return dblValue;
		}
		set
		{
			if (value == double.MaxValue)
			{
				base.Node.Attributes.RemoveNamedItem("Max");
				return;
			}
			if (value < MinimumValue)
			{
				throw new ArgumentOutOfRangeException();
			}
			SPGlobal.SetNamedDoubleItem(base.Node.OwnerDocument, base.Node, "Max", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to render the field as a percentage. </summary>
	/// <returns>true to render the field as a percentage; otherwise, false.</returns>
	public virtual bool ShowAsPercentage
	{
		get
		{
			if (base.HasExternalDataSource)
			{
				return false;
			}
			return GetFieldBoolValue("Percentage");
		}
		set
		{
			if (base.HasExternalDataSource)
			{
				SPExternalList.ThrowNotSupportedExceptionForProperty("ShowAsPercentage", fInPropertyGetter: false, GetType());
			}
			SetFieldBoolValue("Percentage", value);
		}
	}

	/// <summary>Gets the default value object based on the field type.</summary>
	/// <returns>An object that represents the default value object.</returns>
	public override object DefaultValueTyped
	{
		get
		{
			string text = (string)base.DefaultValueTyped;
			if (text == null)
			{
				return null;
			}
			try
			{
				return Convert.ToDouble(text, CultureInfo.InvariantCulture);
			}
			catch (FormatException)
			{
				return null;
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
			if (GetType() == typeof(SPFieldNumber))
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldNumber" /> class based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the number field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldNumber(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldNumber" /> class based on the specified field collection, type name, and display name. Use this constructor to create a field that does not exist in the collection.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the computed field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.Number.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the new field.</param>
	public SPFieldNumber(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldNumber(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	internal SPFieldNumber(SPFieldCollection fields, int index, string typeName)
		: base(fields, index, typeName)
	{
	}

	private static string AutoTrimDecimals(string strData, CultureInfo culture)
	{
		string numberDecimalSeparator = culture.NumberFormat.NumberDecimalSeparator;
		int num = strData.IndexOf(numberDecimalSeparator);
		if (num < 0)
		{
			return strData;
		}
		int num2 = strData.Length - 1;
		while (num2 > num && strData[num2] == '0')
		{
			num2--;
		}
		if (num2 > num)
		{
			num2++;
		}
		return strData.Substring(0, num2);
	}

	/// <summary>Returns the field value as plain text based on the specified data, culture information, Boolean value, and number format.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="data">A System.Double object that represents the value to convert to plain text.</param>
	/// <param name="culture">A System.Globalization.CultureInfo object that contains information about the specific culture represented through the field.</param>
	/// <param name="showAsPercentage">true to display field values as a percentage; otherwise, false.</param>
	/// <param name="displayFormat">An <see cref="T:Microsoft.SharePoint.SPNumberFormatTypes" /> value that specifies the number of decimal places to use.</param>
	public static string GetFieldValueAsText(double data, CultureInfo culture, bool showAsPercentage, SPNumberFormatTypes displayFormat)
	{
		string strData;
		if (showAsPercentage)
		{
			if (displayFormat == SPNumberFormatTypes.Automatic)
			{
				data *= 100.0;
				strData = ((!(data < 0.0)) ? data.ToString("N15", culture) : (0.0 - data).ToString("N15", culture));
				strData = AutoTrimDecimals(strData, culture);
				string percentSymbol = culture.NumberFormat.PercentSymbol;
				if (data < 0.0)
				{
					string negativeSign = culture.NumberFormat.NegativeSign;
					switch (culture.NumberFormat.PercentNegativePattern)
					{
					case 0:
						strData = negativeSign + strData + " " + percentSymbol;
						break;
					case 1:
						strData = negativeSign + strData + percentSymbol;
						break;
					case 2:
						strData = negativeSign + percentSymbol + strData;
						break;
					}
				}
				else
				{
					switch (culture.NumberFormat.PercentPositivePattern)
					{
					case 0:
						strData = strData + " " + percentSymbol;
						break;
					case 1:
						strData += percentSymbol;
						break;
					case 2:
						strData = percentSymbol + strData;
						break;
					}
				}
			}
			else
			{
				int num = (int)displayFormat;
				string text = "P" + num.ToString(CultureInfo.InvariantCulture);
				strData = data.ToString(text, culture);
			}
		}
		else if (displayFormat == SPNumberFormatTypes.Automatic)
		{
			strData = ((!(data < 0.0)) ? data.ToString("N15", culture) : (0.0 - data).ToString("N15", culture));
			strData = AutoTrimDecimals(strData, culture);
			if (data < 0.0)
			{
				string negativeSign2 = culture.NumberFormat.NegativeSign;
				switch (culture.NumberFormat.NumberNegativePattern)
				{
				case 0:
					strData = "(" + strData + ")";
					break;
				case 1:
					strData = negativeSign2 + strData;
					break;
				case 2:
					strData = negativeSign2 + " " + strData;
					break;
				case 3:
					strData += negativeSign2;
					break;
				case 4:
					strData = strData + " " + negativeSign2;
					break;
				}
			}
		}
		else
		{
			int num2 = (int)displayFormat;
			string text2 = "N" + num2.ToString(CultureInfo.InvariantCulture);
			strData = data.ToString(text2, culture);
		}
		return strData;
	}

	/// <summary>Returns the field value as plain text.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null || string.IsNullOrEmpty(value.ToString()))
		{
			return string.Empty;
		}
		double data = Convert.ToDouble(value, CultureInfo.InvariantCulture);
		CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
		return GetFieldValueAsText(data, currentCulture, ShowAsPercentage, DisplayFormat);
	}

	/// <summary>Returns the field value in HTML format based on the specified data, culture information, Boolean value, and number format in order to render the field value directly on the page.</summary>
	/// <returns>A string that contains the value in HTML format.</returns>
	/// <param name="data">A System.Double object that represents the value to convert to HTML format.</param>
	/// <param name="culture">A System.Globalization.CultureInfo object that contains information about the specific culture represented through the field.</param>
	/// <param name="showAsPercentage">true to display field values as a percentage; otherwise, false.</param>
	/// <param name="displayFormat">An <see cref="T:Microsoft.SharePoint.SPNumberFormatTypes" /> value that specifies the number of decimal places to use.</param>
	public static string GetFieldValueAsHtml(double data, CultureInfo culture, bool showAsPercentage, SPNumberFormatTypes displayFormat)
	{
		return SPHttpUtility.HtmlEncode(GetFieldValueAsText(data, culture, showAsPercentage, displayFormat));
	}

	/// <summary>Returns the field value to render in Edit mode in Edit and New forms.</summary>
	/// <returns>A string that contains the field value to render in Edit mode.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public override string GetFieldValueForEdit(object value)
	{
		if (value == null || string.IsNullOrEmpty(value.ToString()))
		{
			return string.Empty;
		}
		double num = Convert.ToDouble(value, CultureInfo.InvariantCulture);
		CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
		if (ShowAsPercentage)
		{
			num *= 100.0;
		}
		return GetFieldValueAsText(num, currentCulture, showAsPercentage: false, DisplayFormat);
	}

	/// <summary>Converts the specified value into a field type value object when the field type requires a complex data type that is different from the parent field type.</summary>
	/// <returns>An object that represents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return value;
		}
		return Convert.ToDouble(value, CultureInfo.InvariantCulture);
	}

	public override void ParseAndSetValue(SPListItem item, string value)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		item[base.InternalName] = ParseValue(item, value);
	}

	public override object ParseValue(SPListItem item, string value)
	{
		CheckRequiredValue(value);
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		value = value.Trim();
		CultureInfo currentCulture = CultureInfo.CurrentCulture;
		string percentSymbol = currentCulture.NumberFormat.PercentSymbol;
		string negativeSign = currentCulture.NumberFormat.NegativeSign;
		bool flag = false;
		if (!string.IsNullOrEmpty(percentSymbol))
		{
			if (value.EndsWith(percentSymbol, StringComparison.Ordinal))
			{
				value = value.Substring(0, value.Length - percentSymbol.Length).Trim();
				flag = true;
			}
			else if (value.EndsWith(percentSymbol + negativeSign, StringComparison.Ordinal))
			{
				value = value.Substring(0, value.Length - percentSymbol.Length - negativeSign.Length).Trim() + negativeSign;
				flag = true;
			}
			else if (value.StartsWith(negativeSign + percentSymbol, StringComparison.Ordinal) || value.StartsWith(percentSymbol + negativeSign, StringComparison.Ordinal))
			{
				value = negativeSign + value.Substring(negativeSign.Length + percentSymbol.Length).Trim();
				flag = true;
			}
			else if (value.StartsWith(percentSymbol, StringComparison.Ordinal))
			{
				value = value.Substring(percentSymbol.Length).Trim();
				flag = true;
			}
		}
		double num;
		try
		{
			num = double.Parse(value, NumberStyles.Any, currentCulture);
		}
		catch (FormatException)
		{
			throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "SPFieldNumberValidationMessage"));
		}
		bool flag2 = ShowAsPercentage || flag;
		if (flag2)
		{
			num /= 100.0;
		}
		return VerifyMinMaxValue(num, MinimumValue, MaximumValue, DisplayFormat, flag2);
	}

	internal void SetMinimumAndMaximum(double minimumValue, double maximumValue)
	{
		if (minimumValue > maximumValue)
		{
			throw new ArgumentOutOfRangeException();
		}
		if (minimumValue == double.MinValue)
		{
			base.Node.Attributes.RemoveNamedItem("Min");
		}
		else
		{
			SPGlobal.SetNamedDoubleItem(base.Node.OwnerDocument, base.Node, "Min", minimumValue);
		}
		if (maximumValue == double.MaxValue)
		{
			base.Node.Attributes.RemoveNamedItem("Max");
		}
		else
		{
			SPGlobal.SetNamedDoubleItem(base.Node.OwnerDocument, base.Node, "Max", maximumValue);
		}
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
		double num2 = (double)GetFieldValue(lhs);
		double value = (double)GetFieldValue(rhs);
		return num2.CompareTo(value);
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.Eq && op != SPDataCompOp.Neq && op != SPDataCompOp.Gt && op != SPDataCompOp.Lt && op != SPDataCompOp.Geq && op != SPDataCompOp.Leq && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}

	public override object ValidateAndParseValue(SPListItem item, string value)
	{
		CheckRequiredValue(value);
		object obj;
		try
		{
			obj = ParseValue(item, value);
		}
		catch (FormatException)
		{
			throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "NumberIncorrectFormat"));
		}
		catch (OverflowException)
		{
			throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "NumberFieldValueOverflow"));
		}
		if (obj == null)
		{
			if (base.Required)
			{
				throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "MissingRequiredField"));
			}
			return null;
		}
		return VerifyMinMaxValue((double)obj, MinimumValue, MaximumValue, DisplayFormat, ShowAsPercentage);
	}

	internal static double VerifyMinMaxValue(double fieldValueDouble, double minValue, double maxValue, SPNumberFormatTypes format, bool showAsPercentage)
	{
		CultureInfo currentUICulture = Thread.CurrentThread.CurrentUICulture;
		if (minValue != double.MinValue && maxValue != double.MaxValue)
		{
			if (fieldValueDouble < minValue || fieldValueDouble > maxValue)
			{
				double data = (showAsPercentage ? (minValue * 100.0) : minValue);
				double data2 = (showAsPercentage ? (maxValue * 100.0) : maxValue);
				throw new SPFieldValidationException(SPResource.GetString(currentUICulture, "NumberFieldRangeError", GetFieldValueAsHtml(data, currentUICulture, showAsPercentage: false, format), GetFieldValueAsHtml(data2, currentUICulture, showAsPercentage: false, format)));
			}
		}
		else if (minValue != double.MinValue)
		{
			if (fieldValueDouble < minValue)
			{
				double data3 = (showAsPercentage ? (minValue * 100.0) : minValue);
				throw new SPFieldValidationException(SPResource.GetString(currentUICulture, "NumberFieldGreaterRangeError", GetFieldValueAsHtml(data3, currentUICulture, showAsPercentage: false, format)));
			}
		}
		else if (maxValue != double.MaxValue && fieldValueDouble > maxValue)
		{
			double data4 = (showAsPercentage ? (maxValue * 100.0) : maxValue);
			throw new SPFieldValidationException(SPResource.GetString(currentUICulture, "NumberFieldLessRangeError", GetFieldValueAsHtml(data4, currentUICulture, showAsPercentage: false, format)));
		}
		return fieldValueDouble;
	}

	public override Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (m_fieldSchema == null)
		{
			m_fieldSchema = base.GetJsonClientFormFieldSchema(mode);
			bool showAsPercentage = ShowAsPercentage;
			m_fieldSchema["ShowAsPercentage"] = showAsPercentage;
		}
		return m_fieldSchema;
	}
}
