using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Defines the edit mode settings link in the upper right corner of the page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EditModeSettingsLink : Control, IDesignTimeHtmlProvider
{
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		return StringResourceManager.GetString(LocStringId.MultPages_WebPartPageMenuDesignTime_Label);
	}

	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		PageInfo pageInfo = PageInfo.GetPageInfo();
		if (pageInfo != null && (pageInfo.IsInEditMode || pageInfo.CategoryId == Guid.Empty) && LocControlsHelper.ShouldShowSettingsDropDown(Page))
		{
			SettingsLink settingsLink = new SettingsLink();
			Controls.Add(settingsLink);
			settingsLink.RenderControl(output);
			Controls.Remove(settingsLink);
		}
	}

	/// <summary>Initializes a new instance of the EditModeSettingsLink class.</summary>
	public EditModeSettingsLink()
	{
	}
}
