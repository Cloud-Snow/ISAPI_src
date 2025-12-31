using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AsSeenBy : DropDownListLoc
{
	private UserProfile objProfile;

	protected override void OnInit(EventArgs e)
	{
		base.SelectedIndexChanged += ddlSelectedIndexChanged;
		Items.Clear();
		ListItem item = new ListItem(StringResourceManager.GetString(LocStringId.MyPage_PrivacyLevel_Private_Text), 4460.ToString(NumberFormatInfo.CurrentInfo));
		Items.Add(item);
		item = new ListItem(StringResourceManager.GetString(LocStringId.MyPage_PrivacyLevel_Manager_Text), 4464.ToString(NumberFormatInfo.CurrentInfo));
		Items.Add(item);
		item = new ListItem(StringResourceManager.GetString(LocStringId.MyPage_PrivacyLevel_Org_Text), 4462.ToString(NumberFormatInfo.CurrentInfo));
		Items.Add(item);
		item = new ListItem(StringResourceManager.GetString(LocStringId.MyPage_PrivacyLevel_Contacts_Text), 4463.ToString(NumberFormatInfo.CurrentInfo));
		Items.Add(item);
		item = new ListItem(StringResourceManager.GetString(LocStringId.MyPage_PrivacyLevel_Public_Text), 4461.ToString(NumberFormatInfo.CurrentInfo));
		Items.Add(item);
		if ((!Page.IsPostBack || Page.IsCrossPagePostBack) && !base.DesignMode)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "privacy");
			SelectedValue = ((!string.IsNullOrEmpty(value)) ? value : 4461.ToString(NumberFormatInfo.CurrentInfo));
		}
		base.ToolTipLocId = LocStringId.MyPage_AsSeenByTooltip_Text;
	}

	private static Privacy RetrievePrivacyFromQueryString(Page page, Privacy defaultPrivacy)
	{
		LocStringId? locStringId = SPRequestParameterUtility.TryGetValue<LocStringId?>(page.Request, "privacy");
		if (locStringId.HasValue)
		{
			switch (locStringId)
			{
			case LocStringId.MyPage_PrivacyLevel_Private_Text:
				return Privacy.Private;
			case LocStringId.MyPage_PrivacyLevel_Manager_Text:
				return Privacy.Manager;
			case LocStringId.MyPage_PrivacyLevel_Org_Text:
				return Privacy.Organization;
			case LocStringId.MyPage_PrivacyLevel_Contacts_Text:
				return Privacy.Contacts;
			case LocStringId.MyPage_PrivacyLevel_Public_Text:
				return Privacy.Public;
			}
		}
		return defaultPrivacy;
	}

	private void ddlSelectedIndexChanged(object sender, EventArgs e)
	{
		string rawUrl = HttpContext.Current.Request.RawUrl;
		string strUrl = rawUrl.Split(new char[1] { '?' }, StringSplitOptions.RemoveEmptyEntries)[0];
		string[] allKeys = Page.Request.QueryString.AllKeys;
		foreach (string text in allKeys)
		{
			if (text != "privacy")
			{
				strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, text, SPRequestParameterUtility.GetValue<string>(Page.Request, text));
			}
		}
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "privacy", SelectedValue);
		SPUtility.Redirect(strUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	public static Privacy GetEffectivePrivacy(Page page)
	{
		if (page == null)
		{
			return Privacy.Private;
		}
		AsSeenBy asSeenBy = null;
		if (page.Master != null && page.Master.FindControl("PlaceholderMain") is ContentPlaceHolder contentPlaceHolder)
		{
			asSeenBy = contentPlaceHolder.FindControl("ddlAsSeenBy") as AsSeenBy;
		}
		if (asSeenBy != null && !asSeenBy.IsHidden())
		{
			return RetrievePrivacyFromQueryString(page, Privacy.Public);
		}
		return Privacy.Private;
	}

	private bool IsHidden()
	{
		objProfile = ProfilePropertyLoader.GetPageProfile(Page);
		if (objProfile != null)
		{
			return !objProfile.IsSelf;
		}
		return true;
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (IsHidden())
		{
			Visible = false;
		}
		else
		{
			base.OnPreRender(e);
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		writer.WriteLine("<div class=\"ms-profileasseenby\">");
		writer.AddAttribute(HtmlTextWriterAttribute.For, ClientID);
		writer.RenderBeginTag(HtmlTextWriterTag.Label);
		writer.WriteEncodedText(StringResourceManager.GetString(LocStringId.MyPage_AsSeenBy_Text) + " ");
		writer.RenderEndTag();
		base.Render(writer);
		writer.WriteLine("</div>");
	}
}
