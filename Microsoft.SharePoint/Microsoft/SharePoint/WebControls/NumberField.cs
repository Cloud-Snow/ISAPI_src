using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field on a form page (not a list view page) as a number. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class NumberField : BaseNumberField
{
	/// <summary>Gets the value of the field as it appears in the UI. </summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the field value as it appears in the UI. </returns>
	public override object Value
	{
		get
		{
			SPFieldNumber sPFieldNumber = (SPFieldNumber)Field;
			if (sPFieldNumber == null)
			{
				return null;
			}
			if (sPFieldNumber.ShowAsPercentage)
			{
				if (base.Value == null)
				{
					return null;
				}
				return (double)base.Value / 100.0;
			}
			return base.Value;
		}
	}

	/// <summary>Gets the name of the default alternate rendering template for <see cref="T:Microsoft.SharePoint.WebControls.NumberField" /> controls. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates.</returns>
	protected override string DefaultAlternateTemplateName => "PercentageNumberField";

	/// <summary>Gets the template that renders the <see cref="T:Microsoft.SharePoint.WebControls.NumberField" /> control in the current context. </summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> that renders the control.</returns>
	protected override ITemplate ControlTemplate
	{
		get
		{
			SPFieldNumber sPFieldNumber = (SPFieldNumber)Field;
			if (sPFieldNumber == null)
			{
				return null;
			}
			if (sPFieldNumber.ShowAsPercentage)
			{
				return base.AlternateTemplate;
			}
			return base.Template;
		}
	}

	/// <summary>Verifies that the value of the <see cref="T:Microsoft.SharePoint.WebControls.NumberField" /> control, as it appears in the UI, is within the permissible range for the field. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.ControlMode == SPControlMode.Display || !base.IsValid)
		{
			return;
		}
		SPFieldNumber sPFieldNumber = (SPFieldNumber)Field;
		if (sPFieldNumber == null)
		{
			return;
		}
		double num = sPFieldNumber.MinimumValue;
		double num2 = sPFieldNumber.MaximumValue;
		if (sPFieldNumber.ShowAsPercentage)
		{
			if (num != double.MinValue)
			{
				num *= 100.0;
			}
			if (num2 != double.MaxValue)
			{
				num2 *= 100.0;
			}
		}
		ValidateNumber(num, num2);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.NumberField" /> class. </summary>
	public NumberField()
	{
	}
}
