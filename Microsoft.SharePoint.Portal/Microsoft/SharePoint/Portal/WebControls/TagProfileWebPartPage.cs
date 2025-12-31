using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class TagProfileWebPartPage : Microsoft.SharePoint.WebPartPages.WebPartPage
{
	protected TagProfileTitleControl tagProfileTitle;

	protected PageLevelError pageLevelError;

	private Guid _termID;

	private string _termName;

	public TagProfileWebPartPage()
	{
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		try
		{
			_termID = new Guid(Page.Request[SocialTagUtility.TermIDQueryString]);
		}
		catch (ArgumentNullException)
		{
			Visible = false;
			return;
		}
		catch (FormatException)
		{
			Visible = false;
			return;
		}
		if (Page.IsPostBack)
		{
			return;
		}
		SocialItemType availableSocialItemType = SocialDataGlobal.GetAvailableSocialItemType(Context);
		if (0 == (availableSocialItemType & SocialItemType.Tag))
		{
			tagProfileTitle.Enabled = false;
			WebPartManager currentWebPartManager = WebPartManager.GetCurrentWebPartManager(Page);
			foreach (System.Web.UI.WebControls.WebParts.WebPart webPart in currentWebPartManager.WebParts)
			{
				webPart.Enabled = false;
				webPart.Hidden = true;
			}
			pageLevelError.ErrorTextLocId = LocStringId.TagProfilePage_Message_TaxonomyUnavailable;
		}
		else
		{
			Term term = SocialTagUtility.GetTerm(_termID);
			_termName = term.Name;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			current.MakeTabAvailable("Ribbon.Read");
			current.MakeTabAvailable("Ribbon.TrackTab");
		}
		Control control = base.Master.FindControl("PlaceHolderPageTitle");
		if (control != null)
		{
			string text = StringResourceManager.GetString(LocStringId.TagProfilePage_Title);
			if (!string.IsNullOrEmpty(_termName))
			{
				text = text + " - " + _termName;
			}
			control.Controls.Add(new LiteralControl(SPHttpUtility.HtmlEncode(text)));
		}
	}

	protected override void OnError(EventArgs e)
	{
		base.OnError(e);
		Exception lastError = base.Server.GetLastError();
		ULS.SendTraceTag(1702063923u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "Exception in TagProfileWebPartPage. : {0}.", lastError);
		base.Server.ClearError();
		if (lastError is SqlException)
		{
			ErrorUtility.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.TagProfilePage_ErrorMessage_DB));
		}
		else
		{
			ErrorUtility.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.TagProfilePage_ErrorMessage_Unexpected));
		}
	}
}
