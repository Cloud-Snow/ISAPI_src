using System;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a field that holds a number value (a <see cref="T:System.Double" />). </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileBaseNumberField : SPMobileBaseTextField
{
	private SPMobileBaseNumberFieldValidator m_FieldValidator;

	/// <summary>Gets the field that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseNumberField" /> control is rendering.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldNumber" /> that represents the field that is being rendered. </returns>
	protected virtual SPFieldNumber NumberField => Field as SPFieldNumber;

	/// <summary>Gets or sets the value (a <see cref="T:System.Double" />) of the field in the UI. </summary>
	/// <returns>A <see cref="T:System.Object" /> (castable to a <see cref="T:System.Double" />) that represents the value of the field in the UI. </returns>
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
				num = ParseValue(Text);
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

	/// <summary>Gets the validator control for the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldValidator" /> that verifies the value of the field.</returns>
	protected override SPMobileFieldValidator FieldValidatorControl
	{
		get
		{
			if (m_FieldValidator == null && !ReadOnly && (PageType == PAGETYPE.PAGE_NEWFORM || PageType == PAGETYPE.PAGE_EDITFORM))
			{
				m_FieldValidator = new SPMobileBaseNumberFieldValidator();
				m_FieldValidator.FieldControl = this;
				m_FieldValidator.ControlToValidate = TextBoxControl.ID;
			}
			return m_FieldValidator;
		}
	}

	/// <summary>Gets a child textbox with maximum length of 19.</summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.TextBox" /> that contains the value of the field in the UI. </returns>
	protected override TextBox TextBoxControl
	{
		get
		{
			if (base.TextBoxControl != null && NumberField != null)
			{
				base.TextBoxControl.MaxLength = 19;
			}
			return base.TextBoxControl;
		}
	}

	internal virtual double ParseValue(string numberString)
	{
		if (string.IsNullOrEmpty(numberString))
		{
			throw new ArgumentNullException("numberString");
		}
		return double.Parse(numberString, NumberStyles.Any, Thread.CurrentThread.CurrentCulture);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseNumberField" /> class. </summary>
	public SPMobileBaseNumberField()
	{
	}
}
