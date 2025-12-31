using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders, on a mobile page, a field on a list of meetings that indicates whether the item is a recurring meeting. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileRecurrenceField : SPMobileBaseFieldControl
{
	/// <summary>Gets a value that indicates whether the field is read only. </summary>
	/// <returns>true in all cases.</returns>
	public override bool ReadOnly => true;

	protected override MobileControl CreateControlForNew()
	{
		return null;
	}

	protected override MobileControl CreateControlForEdit()
	{
		SPRecurrenceEventType recurrenceEventType = SPMobileUtility.GetRecurrenceEventType(Item);
		if (recurrenceEventType == SPRecurrenceEventType.Event_Excp_Delete || recurrenceEventType == SPRecurrenceEventType.Event_Recurring || SPMobileUtility.NeedRecurrenceId(Item, SharePointContext))
		{
			string strMessage = SPResource.GetString("MobileCannotUpdateRecurrentItem");
			throw new SPException(strMessage);
		}
		return base.CreateControlForEdit();
	}

	protected override MobileControl CreateControlAsLabel()
	{
		MobileControl result = null;
		if (ItemId >= 0)
		{
			string bstrVarName = "ID";
			string bstrUrl = Field.FieldRenderingControl.PageUri.ToString();
			string empty = string.Empty;
			empty = ((!string.IsNullOrEmpty(ListItem.RecurrenceID)) ? ListItem.RecurrenceID : Convert.ToString(ItemId, CultureInfo.InvariantCulture));
			SPStringCallback sPStringCallback = new SPStringCallback();
			Web.Request.RenderColumn(bstrUrl, List.InternalName, Field.InternalName, Field.FieldRenderingControl.DisplaySize, bRenderAsHtml: true, bstrVarName, empty, null, null, "DisplayMode", "Display", sPStringCallback);
			LabelControl.Text = sPStringCallback.StringResult;
			result = LabelControl;
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileRecurrenceField" /> class. </summary>
	public SPMobileRecurrenceField()
	{
	}
}
