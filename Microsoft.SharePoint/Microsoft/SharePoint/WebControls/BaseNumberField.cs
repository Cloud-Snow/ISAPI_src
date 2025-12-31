using System;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Provides core functionality for classes that render a field on a form page (not a list view page) as a number.  </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class BaseNumberField : BaseTextField
{
	private string m_cssClass;

	/// <summary>Gets or sets the value of the field as it appears in the UI. </summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the field value as it appears in the UI. </returns>
	public override object Value
	{
		get
		{
			if (string.IsNullOrEmpty(Text))
			{
				return null;
			}
			double num;
			try
			{
				num = ParseValue();
			}
			catch (FormatException)
			{
				return null;
			}
			catch (OverflowException)
			{
				return null;
			}
			return num;
		}
		set
		{
			if (value != null)
			{
				SPFieldNumber sPFieldNumber = (SPFieldNumber)Field;
				if (sPFieldNumber != null)
				{
					Text = sPFieldNumber.GetFieldValueForEdit(value);
				}
			}
		}
	}

	/// <summary>Gets or sets the styling class in a cascading style sheet (CSS) file that controls the font family, font size, and possibly other aspects of how the numeral of the field is rendered. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the CSS class. </returns>
	public override string CssClass
	{
		get
		{
			if (m_cssClass == null)
			{
				m_cssClass = "ms-input";
			}
			return m_cssClass;
		}
		set
		{
			m_cssClass = value;
		}
	}

	/// <summary>Gets the name of the default rendering template for controls derived from <see cref="T:Microsoft.SharePoint.WebControls.BaseNumberField" />. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates.</returns>
	protected override string DefaultTemplateName => "NumberField";

	/// <summary>Verifies that the value of <see cref="T:Microsoft.SharePoint.WebControls.BaseNumberField" />, as it appears in the UI, is a permissible value for the field. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.ControlMode != SPControlMode.Display && base.IsValid)
		{
			base.Validate();
			SPFieldNumber sPFieldNumber = (SPFieldNumber)Field;
			double minimumValue = sPFieldNumber.MinimumValue;
			double maximumValue = sPFieldNumber.MaximumValue;
			ValidateNumber(minimumValue, maximumValue);
		}
	}

	/// <summary>Verifies that the value of the <see cref="T:Microsoft.SharePoint.WebControls.BaseNumberField" />, as it appears in the UI, is between two specified values, inclusive. </summary>
	/// <param name="minValue">The minimum permissible value for the field.</param>
	/// <param name="maxValue">The maximum permissible value for the field.</param>
	protected void ValidateNumber(double minValue, double maxValue)
	{
		base.IsValid = true;
		if (string.IsNullOrEmpty(Text))
		{
			return;
		}
		double num;
		try
		{
			num = ParseValue();
		}
		catch (FormatException)
		{
			base.IsValid = false;
			base.ErrorMessage = SPResource.GetString("NumberIncorrectFormat");
			return;
		}
		catch (OverflowException)
		{
			base.IsValid = false;
			base.ErrorMessage = SPResource.GetString("NumberFieldValueOverflow");
			return;
		}
		CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
		SPFieldNumber sPFieldNumber = (SPFieldNumber)Field;
		if (minValue != double.MinValue && maxValue != double.MaxValue)
		{
			if (num < minValue || num > maxValue)
			{
				base.ErrorMessage = SPResource.GetString("NumberFieldRangeError", SPFieldNumber.GetFieldValueAsHtml(minValue, currentCulture, showAsPercentage: false, sPFieldNumber.DisplayFormat), SPFieldNumber.GetFieldValueAsHtml(maxValue, currentCulture, showAsPercentage: false, sPFieldNumber.DisplayFormat));
				base.IsValid = false;
			}
		}
		else if (minValue != double.MinValue)
		{
			if (num < minValue)
			{
				base.ErrorMessage = SPResource.GetString("NumberFieldGreaterRangeError", SPFieldNumber.GetFieldValueAsHtml(minValue, currentCulture, showAsPercentage: false, sPFieldNumber.DisplayFormat));
				base.IsValid = false;
			}
		}
		else if (maxValue != double.MaxValue && num > maxValue)
		{
			base.ErrorMessage = SPResource.GetString("NumberFieldLessRangeError", SPFieldNumber.GetFieldValueAsHtml(maxValue, currentCulture, showAsPercentage: false, sPFieldNumber.DisplayFormat));
			base.IsValid = false;
		}
	}

	/// <summary>Converts the field's value to a <see cref="T:System.Double" />. </summary>
	/// <returns>A <see cref="T:System.Double" /> that represents the field's value. </returns>
	protected virtual double ParseValue()
	{
		return double.Parse(Text, NumberStyles.Any, Thread.CurrentThread.CurrentCulture);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.BaseNumberField" /> class. </summary>
	protected BaseNumberField()
	{
	}
}
