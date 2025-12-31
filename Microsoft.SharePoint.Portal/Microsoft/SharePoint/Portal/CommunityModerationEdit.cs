using System;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CommunityModerationEdit : LayoutsPageBase
{
	protected ReportedCommentsControl ReportedComments;

	protected HtmlGenericControl AbuseReportsCount;

	protected PlaceHolder ListFormWebPartPlaceHolder;

	private SPWeb m_web;

	private SPList m_list;

	private int m_discussionItemId;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		m_web = SPControl.GetContextWeb(Context);
		m_web.CheckPermissions(SPBasePermissions.ViewFormPages);
		m_list = m_web.Lists.GetList(SPRequestParameterUtility.GetValue<Guid?>(base.Request, "List", SPRequestParameterSource.QueryStringValues).Value, fetchMetadata: true);
		int? num = SPRequestParameterUtility.TryGetValue<int?>(base.Request, "ID", SPRequestParameterSource.QueryStringValues);
		m_discussionItemId = 0;
		if (num.HasValue)
		{
			m_discussionItemId = num.Value;
			AddListFormWebPart();
		}
	}

	protected Control FindNestedControl(string id, Control parentControl)
	{
		if (parentControl.ID == id)
		{
			return parentControl;
		}
		foreach (Control control2 in parentControl.Controls)
		{
			Control control = FindNestedControl(id, control2);
			if (control != null)
			{
				return control;
			}
		}
		return null;
	}

	private void AddListFormWebPart()
	{
		ListFormWebPart listFormWebPart = new ListFormWebPart();
		listFormWebPart.ID = "idCommunityEditFormWebPart";
		((IListWebPart)listFormWebPart).ListId = m_list.ID;
		((IListWebPart)listFormWebPart).PageType = PAGETYPE.PAGE_EDITFORM;
		listFormWebPart.ListItemId = m_discussionItemId;
		listFormWebPart.ChromeType = PartChromeType.None;
		listFormWebPart.TemplateName = "CommunityModerationEditForm";
		ListFormWebPartPlaceHolder.Controls.Add(listFormWebPart);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		CssRegistration.Register(CommunitiesConstants.CommunitiesCssFile);
		AbuseReportsCount = (HtmlGenericControl)FindNestedControl("AbuseReportsCount", Page);
		ReportedComments = (ReportedCommentsControl)FindNestedControl("ReportedComments", Page);
		SPListItem itemById = m_list.GetItemById(m_discussionItemId);
		if (ReportedComments != null && AbuseReportsCount != null)
		{
			ReportedComments.DiscussionItem = itemById;
			AbuseReportsCount.InnerHtml = itemById[CommunitiesConstants.AbuseReports_Count_FieldId].ToString();
		}
	}
}
