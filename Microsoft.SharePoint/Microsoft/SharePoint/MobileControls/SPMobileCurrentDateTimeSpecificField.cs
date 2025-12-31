using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a field for a date and time value on a mobile page, in a way that is appropriate for the type of page, such as New, Edit, or Display; and this class also supplies the current local time to the appropriate field on the New page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileCurrentDateTimeSpecificField : SPMobileDateTimeField
{
	/// <summary>Gets or sets the value of the <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> object that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCurrentDateTimeSpecificField" /> control renders.</summary>
	/// <returns>A <see cref="T:System.Object" /> instance, specifically, a <see cref="T:System.DateTime" /> object, that represents the current value of the <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> object that is rendered by the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCurrentDateTimeSpecificField" /> class. </returns>
	public override object ItemFieldValue
	{
		get
		{
			if (PageType == PAGETYPE.PAGE_NEWFORM && RegionalSettings != null && RegionalSettings.TimeZone != null)
			{
				SPTimeZone timeZone = RegionalSettings.TimeZone;
				return timeZone.UTCToLocalTime(DateTime.UtcNow);
			}
			return base.ItemFieldValue;
		}
		set
		{
			base.ItemFieldValue = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCurrentDateTimeSpecificField" /> class. </summary>
	public SPMobileCurrentDateTimeSpecificField()
	{
	}
}
