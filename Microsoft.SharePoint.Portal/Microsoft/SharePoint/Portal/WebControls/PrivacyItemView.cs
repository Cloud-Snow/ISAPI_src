using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class PrivacyItemView : QueryResultBase, IDesignTimeHtmlProvider
{
	protected LinkProvider m_LinkProvider;

	protected int m_nTotalMatches;

	protected override string DesignTimeHtml
	{
		get
		{
			string text = string.Empty;
			if (Title != null && Title.Length > 0)
			{
				text = Title + ": ";
			}
			return text + StringResourceManager.GetString(LocStringId.MultWebParts_DefaultDesignTimeMessage_Label);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		string designTimeHtml = DesignTimeHtml;
		if (designTimeHtml != null && designTimeHtml.Length > 0)
		{
			base.UseDefaultStyles = base.UseDefaultStylesWithDesignTimeText;
			return designTimeHtml;
		}
		return null;
	}

	public PrivacyItemView(LinkProvider linkProvider)
	{
		m_LinkProvider = linkProvider;
		base.DesignTimeUseNoResults = false;
		base.ShouldEncodeUrlBasePath = false;
		base.RenderDesignTimeAsNormal = true;
		RowNumberForEachItem = 1;
		base.ExpandGroupString = StringResourceManager.GetString(m_LinkProvider.ExpandGroupLocId);
		base.CollapseGroupString = StringResourceManager.GetString(m_LinkProvider.CollapseGroupLocId);
		SupportSearchSummary = false;
		base.SupportCopySearchResult = false;
		SupportQueryTime = false;
		base.SupportExpandCollapseAll = false;
		SupportShowHideDetail = false;
		base.EnableGroupSeeFullListLink = false;
		SupportRowSeparator = true;
		base.EnableSmartGrouping = true;
		base.EnableGroupTypeInGroupbyTitle = false;
		base.LocIdForEmptyGroupTitle = LocStringId.QuickLinks_DefaultGroup_Text;
	}

	protected override void OnLoad(object sender, EventArgs e)
	{
		ScriptLink.Register(Page, "portal.js", localizable: false);
		try
		{
			m_LinkProvider.OnInit(GetUserProfile());
		}
		catch (PrivacyPolicyNotFoundException ex)
		{
			ULS.SendTraceTag(930115956u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Critical Error retrieving privacy policy: {0}", ex);
			throw new SPException(StringResourceManager.GetString(LocStringId.PrivacyItem_Error_PrivacyPolicyNotFoundException_Text));
		}
		if (m_LinkProvider.IsFeatureDisabled)
		{
			Hidden = true;
		}
		base.OnLoad(sender, e);
	}

	internal override string GenerateHtmlGroupTitle(DataRow objectDataRow, string strGroupByWhichColumnName, GroupKeyInfo gki, int iGroupIndex)
	{
		if (!m_bNeedGroupBy)
		{
			return string.Empty;
		}
		string empty = string.Empty;
		empty = ((!string.IsNullOrEmpty(gki.strGroupKey)) ? gki.strGroupKey : base.TextForEmptyGroupTitle);
		StringBuilder stringBuilder = AcquireStringBuilder(256);
		stringBuilder.Append("<SPAN class=\"ms-sectionheader\" tabindex=\"0\" alt=\"");
		stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(empty));
		stringBuilder.Append("\">");
		if (empty == QuickLinksConstants.LocString_BestBetGroup)
		{
			stringBuilder.Append("<img src=\"");
			stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(SafeGetResourceFileUrl(ResourceFileContext.SharedImage, "star.gif")));
			stringBuilder.Append("\" alt=\"");
			stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(GetLocResourceString(LocStringId.SearchResult_BestBetAlt_Text)));
			stringBuilder.Append("\"> ");
		}
		stringBuilder.Append(SPHttpUtility.HtmlEncode(empty));
		stringBuilder.Append("</SPAN>");
		string result = stringBuilder.ToString();
		ReleaseStringBuilder(stringBuilder);
		return result;
	}

	protected override object GetQueryResults(object obj)
	{
		if (SPServiceContext.Current == null)
		{
			return null;
		}
		if (Hidden)
		{
			return null;
		}
		string detailLink = m_LinkProvider.GetDetailLink();
		if (detailLink != null)
		{
			TitleUrl = SPHttpUtility.HtmlUrlAttributeEncode(detailLink);
		}
		DataSet dataSet = GetDataSet();
		if (dataSet != null)
		{
			m_nTotalMatches = ((dataSet.Tables.Count > 0) ? dataSet.Tables[0].Rows.Count : 0);
		}
		return dataSet;
	}

	protected virtual DataSet GetDataSet()
	{
		StopProcessingRequestIfNotNeeded();
		DataSet dataSet = m_LinkProvider.GetDataSet(Page);
		if (dataSet != null)
		{
			dataSet.Tables[0].Columns["PageURL"].ColumnName = "DAV:href";
			if (dataSet.Tables[0].Columns.Contains("ContentClass"))
			{
				dataSet.Tables[0].Columns["ContentClass"].ColumnName = "DAV:contentclass";
			}
		}
		return dataSet;
	}

	protected UserProfile GetUserProfile()
	{
		if (Page is IPersonalPage)
		{
			ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
			if (!((IPersonalPage)Page).IsPersonal && (profilePropertyLoader == null || profilePropertyLoader.IsError))
			{
				Hidden = true;
				return null;
			}
			if (profilePropertyLoader == null)
			{
				return ProfileLoader.GetProfileLoader().GetUserProfile();
			}
			return profilePropertyLoader.ProfileLoaded;
		}
		try
		{
			return PersonalSpaceGlobal2.GetUserProfileNotPersonalPage(Page);
		}
		catch (UnauthorizedAccessException)
		{
			Hidden = true;
			return null;
		}
	}

	protected void GenerateHtmlForPrivacyLevel(StringBuilder strbColumnHtml, Privacy privacyLevel, Privacy selectedPrivacy, Privacy defaultPrivacy)
	{
		strbColumnHtml.Append("<option value='");
		int num = (int)privacyLevel;
		strbColumnHtml.Append(num.ToString(NumberFormatInfo.CurrentInfo));
		strbColumnHtml.Append("'");
		if (privacyLevel == selectedPrivacy)
		{
			strbColumnHtml.Append(" selected");
		}
		strbColumnHtml.Append(">");
		if (privacyLevel == defaultPrivacy)
		{
			strbColumnHtml.Append("[");
		}
		strbColumnHtml.Append(UserProfileGlobal.GetPublicOrPrivateLocalizedString(privacyLevel));
		if (privacyLevel == defaultPrivacy)
		{
			strbColumnHtml.Append("]");
		}
		strbColumnHtml.Append("</option>");
	}
}
