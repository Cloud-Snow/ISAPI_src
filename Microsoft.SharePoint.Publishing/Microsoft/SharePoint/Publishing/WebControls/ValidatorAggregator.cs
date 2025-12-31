using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents a list of validators for a control.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ValidatorAggregator : PlaceHolder
{
	/// <summary>Gets or sets the control to validate.</summary>
	/// <returns>A string representing the name of the control to validate.</returns>
	[Category("Behavior")]
	[DefaultValue("")]
	[IDReferenceProperty]
	[Themeable(false)]
	[TypeConverter(typeof(ValidatedControlConverter))]
	public string ControlToValidate
	{
		get
		{
			object obj = ViewState["ControlToValidate"];
			if (obj != null)
			{
				return (string)obj;
			}
			return string.Empty;
		}
		set
		{
			ViewState["ControlToValidate"] = value;
		}
	}

	/// <summary>Gets or sets the view state of the control.</summary>
	/// <returns>One of the enumeration values of type <see cref="T:" /><see cref="System.Web.UI.WebControls" /><see cref=".ValidatorDisplay" /> that specifies the display view state of the control. The default is ValidatorDisplay.Static.</returns>
	[Category("Appearance")]
	[DefaultValue(ValidatorDisplay.Static)]
	[Themeable(false)]
	public ValidatorDisplay Display
	{
		get
		{
			object obj = ViewState["Display"];
			if (obj != null)
			{
				return (ValidatorDisplay)obj;
			}
			return ValidatorDisplay.Static;
		}
		set
		{
			if (value < ValidatorDisplay.None || value > ValidatorDisplay.Dynamic)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			ViewState["Display"] = value;
		}
	}

	internal ValidatorAggregator()
	{
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e">The properties of the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		DataBind();
		EnsureChildControls();
	}

	/// <summary>Binds a data source to the called server control and all of that control's child controls.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void DataBind()
	{
		base.DataBind();
	}

	/// <summary>Adds a validator to the list of validators.</summary>
	/// <param name="validator">A validator derived from <see cref="T:System.Web.UI.WebControls.BaseValidator BaseValidator" />.</param>
	protected void AddChildValidator(BaseValidator validator)
	{
		validator.ControlToValidate = ControlToValidate;
		validator.Display = Display;
		Controls.Add(validator);
	}
}
