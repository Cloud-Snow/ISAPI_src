using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control on a SharePoint mobile web site page that will save the item the user has created, such as a list item, blog post, or blog comment.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileSaveNavigation : SPMobileCancelNavigation
{
	/// <summary>Represents the method that will handle the <see cref="E:System.Web.UI.MobileControls.Command.Click" /> event of the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileButtonNavigation.CommandControl" /> property of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileSaveNavigation" />. </summary>
	/// <param name="sender">The source of the event. </param>
	/// <param name="e">An <see cref="T:System.EventArgs" /> that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnClick(object sender, EventArgs e)
	{
		base.MobilePage.Validate();
		if (base.MobilePage.IsValid && TrySaveItem())
		{
			SPMobileUtility.Redirect(RedirectUrl, SPRedirectFlags.DoNotEncodeUrl, Context);
		}
	}

	public virtual bool TrySaveItem()
	{
		uint num = 0u;
		foreach (SPMobileBaseFieldControl item in FieldControlCollection)
		{
			num++;
			item.TrySaveFieldValue();
		}
		if (PageType == PAGETYPE.PAGE_EDITFORM)
		{
			if (num >= 0 && num <= 10)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS00TO10);
			}
			else if (num >= 11 && num <= 20)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS11TO20);
			}
			else if (num >= 21 && num <= 30)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS21TO30);
			}
			else if (num >= 31 && num <= 40)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS31TO40);
			}
			else if (num >= 41)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS41UP);
			}
		}
		return SaveButton.SaveItem(SharePointContext, uploadMode: false, string.Empty);
	}

	/// <summary>Saves a comment, post, or other list item, on a SharePoint mobile web site.</summary>
	/// <param name="mobilecontext">An object that holds information about the navigational context of the current page, such as GUID, View, and page type. </param>
	[Obsolete("Use TrySaveItem() instead.")]
	public virtual void SaveItem(SPMobileContext mobilecontext)
	{
		uint num = 0u;
		foreach (SPMobileBaseFieldControl item in FieldControlCollection)
		{
			num++;
			item.TrySaveFieldValue();
		}
		SaveButton.SaveItem(SharePointContext, uploadMode: false, string.Empty);
		if (PageType == PAGETYPE.PAGE_EDITFORM)
		{
			if (num >= 0 && num <= 10)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS00TO10);
			}
			else if (num >= 11 && num <= 20)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS11TO20);
			}
			else if (num >= 21 && num <= 30)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS21TO30);
			}
			else if (num >= 31 && num <= 40)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS31TO40);
			}
			else if (num >= 41)
			{
				SQM.DpIncrementOne(SQMDP.DATAID_MOBILEEDITFIELDS41UP);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileSaveNavigation" /> class. </summary>
	public SPMobileSaveNavigation()
	{
	}
}
