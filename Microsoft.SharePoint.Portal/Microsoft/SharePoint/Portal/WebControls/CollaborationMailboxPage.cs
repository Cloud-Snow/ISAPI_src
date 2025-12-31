using System;
using System.Web;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

public class CollaborationMailboxPage : DeltaPage
{
	protected override void OnPreInit(EventArgs e)
	{
		if (!(base.Request.Params["AjaxDelta"] == "1"))
		{
			if (SPContext.Current.Web.Features[CollaborationMailboxFeatureReceiver.CollaborationMailboxFeatureId] == null)
			{
				string text = base.Request.Params["install"];
				if (!(text == "1"))
				{
					throw new InvalidOperationException("Site Mailbox Feature not active");
				}
				SPWeb web = SPContext.Current.Web;
				if (web.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
				{
					string additionalNodes = "storefront.aspx#vw=AppDetailsView,app=1%3B502a2d54%2D6102%2D4757%2Daaa0%2Da90586106368,clg=2";
					SPUtility.Redirect(SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(web.ServerRelativeUrl, SPUtility.GetLayoutsFolder(web)), additionalNodes), SPRedirectFlags.Static, HttpContext.Current);
					return;
				}
			}
			if (CollaborationMailboxInternalService.IsWebLinked(SPContext.Current.Web))
			{
				string oWACacheAddress = CollaborationMailboxInternalService.GetOWACacheAddress(SPContext.Current.Web);
				if (oWACacheAddress != null)
				{
					SPUtility.Redirect(oWACacheAddress, SPRedirectFlags.Trusted, HttpContext.Current);
					return;
				}
			}
		}
		MasterPageFile = "mailbox.master";
		base.OnPreInit(e);
	}
}
