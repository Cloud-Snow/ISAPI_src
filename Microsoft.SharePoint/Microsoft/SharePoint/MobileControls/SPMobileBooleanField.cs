using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a field that holds a Boolean value. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileBooleanField : SPMobileBaseChoiceField
{
	/// <summary>Gets or sets the value of the field in the UI. </summary>
	/// <returns>A <see cref="T:System.Object" /> (castable to a <see cref="T:System.Boolean" />) that represents the value of the field in the UI. </returns>
	public override object Value => SelectionListControl.Selection != null;

	internal override bool IsViewFilterField => true;

	protected override MobileControl CreateControlForNew()
	{
		MobileControl result = null;
		if (Field != null)
		{
			MobileListItem mobileListItem = new MobileListItem();
			if (!Page.IsPostBack)
			{
				mobileListItem.Selected = Convert.ToBoolean(ItemFieldValue, CultureInfo.InvariantCulture);
			}
			SelectionListControl.SelectType = ListSelectType.CheckBox;
			SelectionListControl.Items.Add(mobileListItem);
			result = SelectionListControl;
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBooleanField" /> class. </summary>
	public SPMobileBooleanField()
	{
	}
}
