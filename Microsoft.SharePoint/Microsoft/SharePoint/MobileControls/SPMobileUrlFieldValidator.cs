using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Verifies the value of a URL field on a mobile page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileUrlFieldValidator : SPMobileFieldValidator
{
	internal SPFieldUrl UrlField => Field as SPFieldUrl;

	/// <summary>Verifies the value of the field in the UI.  </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (!(Field is SPFieldUrl sPFieldUrl))
		{
			return;
		}
		try
		{
			sPFieldUrl.GetValidatedString(FieldControl.Value);
		}
		catch (SPFieldValidationException ex)
		{
			base.IsValid = false;
			base.ErrorMessage = ex.Message;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileUrlFieldValidator" /> class. </summary>
	public SPMobileUrlFieldValidator()
	{
	}
}
