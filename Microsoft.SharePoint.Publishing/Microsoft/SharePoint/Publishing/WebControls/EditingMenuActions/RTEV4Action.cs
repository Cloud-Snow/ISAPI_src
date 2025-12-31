using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RTEV4Action : ConsoleAction
{
	private const string RteRenderingFlag = "SPRteRendering";

	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RTEV4Action" /> object.</summary>
	public RTEV4Action()
	{
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.EditingTools.CPEditTab" };
	}

	public override void RegisterClientData()
	{
		HtmlEditor.DownloadPubRteFilesOnDemand(Page);
	}

	protected override bool ShouldRenderWithoutTabs()
	{
		return IsRteRenderingInEditMode();
	}

	public override bool IsCurrentlyEnabled()
	{
		if (SkipRteRegistration(Page))
		{
			return false;
		}
		return true;
	}

	internal static bool IsRteRenderingInEditMode()
	{
		HttpContext current = HttpContext.Current;
		if (current != null && current.Items.Contains("SPRteRendering"))
		{
			try
			{
				return (bool)current.Items["SPRteRendering"];
			}
			catch (InvalidCastException)
			{
			}
		}
		return false;
	}

	internal static bool SkipRteRegistration(Page page)
	{
		if (page is WikiEditPage && !IsRteRenderingInEditMode())
		{
			return ConsoleUtilities.FormContextMode != SPControlMode.Edit;
		}
		return false;
	}
}
