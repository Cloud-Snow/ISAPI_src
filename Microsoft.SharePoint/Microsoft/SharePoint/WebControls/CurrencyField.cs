using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field on a form page (not a list view page) as a currency value. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CurrencyField : BaseNumberField
{
	/// <summary>Gets the name of the default rendering template for <see cref="T:Microsoft.SharePoint.WebControls.CurrencyField" /> controls. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates.</returns>
	protected override string DefaultTemplateName => "CurrencyField";

	/// <summary>Gets the value of the field as a <see cref="T:System.Double" />. </summary>
	/// <returns>A <see cref="T:System.Double" /> that represents the value of the field. </returns>
	protected override double ParseValue()
	{
		return double.Parse(Text, NumberStyles.Currency, Thread.CurrentThread.CurrentCulture);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.CurrencyField" /> class. </summary>
	public CurrencyField()
	{
	}
}
