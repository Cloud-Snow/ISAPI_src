using System;
using System.Data;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProfileQueryPreferredName : QueryResultBase
{
	private const string strParameterGuid = "guid";

	private const string strImageNew = "newitem.gif";

	private const string strImageDelete = "delitem.gif";

	private const string strImageEdit = "edititem.gif";

	private const string strImageECB = "editicon.gif";

	private int m_nTotalMatches = 50;

	public ProfileQueryPreferredName()
	{
		base.HasOwnQueryContext = true;
		base.SupportSortBy = false;
		base.SupportActionsMenu = false;
		base.SupportItemIcon = false;
		SupportShowHideDetail = false;
		base.IncludeManagementControls = true;
		base.ColumnDisplayNames = StringResourceManager.GetString(LocStringId.UserProfileManage_PreferredName_Text) + "; " + StringResourceManager.GetString(LocStringId.UserProfileManage_AccountName_Text) + "; " + StringResourceManager.GetString(LocStringId.UserProfileManage_Title_Text) + "; " + StringResourceManager.GetString(LocStringId.UserProfileManage_Department_Text) + "; ";
		base.ColumnURIs = "PreferredName, NTName, Title, Department";
		base.ColumnWidths = "25%, 25%, 25%, 25%";
		RowNumberForEachItem = 1;
		base.ColumnNumberForEachItem = 4;
		base.OpenNewWindowForMatchingItems = false;
		base.AdvancedPagingControlMode = 2;
		ChromeType = PartChromeType.None;
		base.SupportPaging = true;
		m_bSupportTrimMatchingItemsToStart = true;
		base.SupportItemIcon = false;
		base.IsItemIconClickable = false;
	}

	protected override string GetItemUrl(DataRow row)
	{
		return UserProfileGlobal.GetUserProfileURL("?guid=", row["UserID"].ToString());
	}

	protected override int GetTotalMatchingItemNum()
	{
		return m_nTotalMatches;
	}

	protected override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		StopProcessingRequestIfNotNeeded();
		DataSet dataSet = new DataSet();
		if (!UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			return dataSet;
		}
		if (startRowIndex == int.MaxValue || endRowIndex == int.MaxValue)
		{
			return dataSet;
		}
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "preferredname");
		if (string.IsNullOrEmpty(value))
		{
			value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "user");
			if (string.IsNullOrEmpty(value))
			{
				m_nTotalMatches = 0;
				NewPageError(LocStringId.UserProfileLoader_Error_UserNotFound_Text);
				return dataSet;
			}
		}
		string[] searchPatterns = value.Split(' ');
		ProfileBase[] array = ProfileSearchManager.GetProfileSearchManager().Search(searchPatterns, ProfileSearchFlags.User);
		if (array != null)
		{
			DataTable dataTable = new DataTable();
			dataTable.Columns.Add("NTName", typeof(string));
			dataTable.Columns.Add("PreferredName", typeof(string));
			dataTable.Columns.Add("Email", typeof(string));
			dataTable.Columns.Add("UserID", typeof(Guid));
			dataTable.Columns.Add("Title", typeof(string));
			dataTable.Columns.Add("Department", typeof(string));
			ProfileBase[] array2 = array;
			foreach (ProfileBase profileBase in array2)
			{
				DataRow dataRow = dataTable.NewRow();
				UserProfile userProfile = profileBase as UserProfile;
				dataRow["UserID"] = userProfile.ID;
				if (userProfile["AccountName"] != null)
				{
					dataRow["NTName"] = userProfile["AccountName"].Value;
				}
				if (userProfile["PreferredName"] != null)
				{
					dataRow["PreferredName"] = userProfile["PreferredName"].Value;
				}
				if (userProfile["WorkEmail"] != null)
				{
					dataRow["Email"] = userProfile["WorkEmail"].Value;
				}
				if (userProfile["Title"] != null)
				{
					dataRow["Title"] = userProfile["Title"].Value;
				}
				if (userProfile["Department"] != null)
				{
					dataRow["Department"] = userProfile["Department"].Value;
				}
				dataTable.Rows.Add(dataRow);
			}
			dataSet.Tables.Add(dataTable);
		}
		if (dataSet != null && dataSet.Tables.Count > 0)
		{
			m_nTotalMatches = dataSet.Tables[0].Rows.Count;
			if (m_nTotalMatches == 1)
			{
				string strValue = dataSet.Tables[0].Rows[0]["NTName"].ToString();
				SPUtility.Redirect(UserProfileGlobal.GetUserProfileURL("?accountname=", strValue), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			else if (m_nTotalMatches == 0)
			{
				if (SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "sr") != null)
				{
					SPUtility.Redirect(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SitePage, "moreinfo.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("p", value), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				}
				else
				{
					NewPageError(LocStringId.UserProfileLoader_Error_UserNotFound_Text);
				}
			}
		}
		else
		{
			NewPageError(LocStringId.UserProfileLoader_Error_UserNotFound_Text);
		}
		return dataSet;
	}

	private void NewPageError(LocStringId id)
	{
		ContentPlaceHolder contentPlaceHolder = Page.Master.FindControl("PlaceholderMain") as ContentPlaceHolder;
		if (contentPlaceHolder != null)
		{
			PageLevelError pageLevelError = (PageLevelError)contentPlaceHolder.FindControl("PageLevelError1");
			if (pageLevelError != null)
			{
				pageLevelError.ErrorText = StringResourceManager.GetString(id);
			}
		}
		if (contentPlaceHolder != null)
		{
			Control control = contentPlaceHolder.FindControl("PageDescriptionLabel");
			if (control != null)
			{
				control.Visible = false;
				Visible = false;
			}
			else
			{
				ChromeType = PartChromeType.Default;
			}
		}
	}
}
