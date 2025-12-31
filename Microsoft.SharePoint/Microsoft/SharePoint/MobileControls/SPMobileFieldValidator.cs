using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Verifies that the value (in the UI) of a particular field for a particular list item meets any restrictions on values for that field. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileFieldValidator : BaseValidator, IValidator
{
	private SPMobileBaseFieldControl m_FieldControl;

	/// <summary>Gets or sets the control that renders the field. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> that renders the field that is validated.</returns>
	public virtual SPMobileBaseFieldControl FieldControl
	{
		get
		{
			return m_FieldControl;
		}
		set
		{
			m_FieldControl = value;
		}
	}

	/// <summary>Gets the field that is being rendered. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPField" /> that is validated.</returns>
	protected virtual SPField Field => FieldControl.Field;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldValidator" /> class. </summary>
	public SPMobileFieldValidator()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool EvaluateIsValid()
	{
		return true;
	}

	/// <summary>When overridden in a derived class, verifies the value of the field in the UI. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public new virtual void Validate()
	{
	}
}
