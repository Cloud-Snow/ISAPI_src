using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

public class RatingsSettingsPage : LayoutsPageBase
{
	private const string ReferrerViewstateKey = "__REFERER__";

	private const string folderContentTypeId = "0x0120";

	private const string documentSetContentTypeId = "0x0120D520";

	protected override SPBasePermissions RightsRequired => SPBasePermissions.ManageLists;

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack)
		{
			return;
		}
		SPList list = SPContext.Current.List;
		bool flag = ContainsFieldById(RatingsFeatureConstants.RatingsFieldGuid_AverageRating, list.Fields);
		bool flag2 = ContainsFieldById(RatingsFeatureConstants.RatingsFieldGuid_RatingCount, list.Fields);
		RadioButton radioButton = (RadioButton)FindNestedControl("RadEnableRatingsYes", Page);
		RadioButton radioButton2 = (RadioButton)FindNestedControl("RadEnableRatingsNo", Page);
		if (flag && flag2)
		{
			radioButton.Checked = true;
		}
		else
		{
			radioButton2.Checked = true;
		}
		if (list.DataSource != null)
		{
			radioButton.Enabled = false;
			radioButton2.Enabled = false;
			Button button = (Button)FindNestedControl("BtnSave", Page);
			if (button != null)
			{
				button.Visible = false;
			}
			EncodedLiteral encodedLiteral = (EncodedLiteral)FindNestedControl("EnableRatingsMessage", Page);
			encodedLiteral.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting((string)HttpContext.GetGlobalResourceObject("sps", "Ratings_DisabledForVirtualListsMessage", CultureInfo.CurrentUICulture));
		}
		ViewState["__REFERER__"] = ResourceFilePath.LayoutsPageUrlWithSubWeb("listedit.aspx") + "?List=" + SPContext.Current.List.ID.ToString("B");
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

	protected void BtnSave_Click(object sender, EventArgs e)
	{
		SPList list = SPContext.Current.List;
		RadioButton radioButton = (RadioButton)FindNestedControl("RadEnableRatingsYes", Page);
		bool flag = true;
		if (radioButton.Checked)
		{
			string strProposedRedirect = (string)ViewState["__REFERER__"];
			using SPLongOperation sPLongOperation = new SPLongOperation(this);
			sPLongOperation.Begin();
			try
			{
				flag = EnableRatings(list, repropagate: true);
			}
			catch (UserProfileApplicationNotAvailableException ex)
			{
				SPUtility.TransferToErrorPage(ex.Message);
			}
			finally
			{
				sPLongOperation.End(strProposedRedirect, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current, null);
			}
		}
		else
		{
			DisableRatings(list);
		}
		list.Update();
		if (flag)
		{
			Redirect();
		}
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static bool EnableRatings(SPList list, bool repropagate)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		bool flag = ContainsFieldById(RatingsFeatureConstants.RatingsFieldGuid_AverageRating, list.Fields);
		bool flag2 = ContainsFieldById(RatingsFeatureConstants.RatingsFieldGuid_RatingCount, list.Fields);
		bool flag3 = DoAllContentTypesContainField(RatingsFeatureConstants.RatingsFieldGuid_AverageRating, list.ContentTypes, excludeFolderContentTypes: true, dontExcludeDocumentSetContentTypes: true);
		bool flag4 = DoAllContentTypesContainField(RatingsFeatureConstants.RatingsFieldGuid_RatingCount, list.ContentTypes, excludeFolderContentTypes: true, dontExcludeDocumentSetContentTypes: true);
		bool flag5 = DoesViewContainField(RatingsFeatureConstants.RatingsFieldGuid_AverageRating, list.DefaultView, list);
		bool flag6 = DoesViewContainField(RatingsFeatureConstants.RatingsFieldGuid_RatingCount, list.DefaultView, list);
		if (flag3 && flag4 && flag5 && flag6)
		{
			return true;
		}
		if (flag || flag2)
		{
			DisableRatings(list);
		}
		RatingsUtility.EnsureRatingsFieldsForList(list);
		if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DeprecateSocialRatings) && repropagate)
		{
			SocialRatingManager srm = new SocialRatingManager(SPServiceContext.Current);
			string baseUrl = list.ParentWeb.Url;
			if (baseUrl.EndsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				baseUrl = baseUrl.TrimEnd('/');
			}
			foreach (SPListItem item in list.Items)
			{
				string itemUrl = item.Url;
				if (itemUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					itemUrl = itemUrl.TrimStart('/');
				}
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					srm.PropagateRating(new Uri(baseUrl + "/" + itemUrl));
				});
			}
		}
		return false;
	}

	internal static void DisableRatings(SPList list)
	{
		SPField fieldById = GetFieldById(RatingsFeatureConstants.RatingsFieldGuid_AverageRating, list.Fields);
		if (fieldById != null)
		{
			list.Fields.Delete(fieldById.InternalName);
		}
		SPField fieldById2 = GetFieldById(RatingsFeatureConstants.RatingsFieldGuid_RatingCount, list.Fields);
		if (fieldById2 != null)
		{
			list.Fields.Delete(fieldById2.InternalName);
		}
		list.Update();
	}

	private static bool DoAllContentTypesContainField(Guid id, SPContentTypeCollection contentTypes, bool excludeFolderContentTypes, bool dontExcludeDocumentSetContentTypes)
	{
		SPContentTypeId sPContentTypeId = new SPContentTypeId("0x0120");
		SPContentTypeId sPContentTypeId2 = new SPContentTypeId("0x0120D520");
		foreach (SPContentType contentType in contentTypes)
		{
			if ((!excludeFolderContentTypes || (!contentType.Id.Equals(sPContentTypeId) && !contentType.Id.IsChildOf(sPContentTypeId)) || (dontExcludeDocumentSetContentTypes && (contentType.Id.Equals(sPContentTypeId2) || contentType.Id.IsChildOf(sPContentTypeId2)))) && !ContainsFieldById(id, contentType.Fields))
			{
				return false;
			}
		}
		return true;
	}

	private static bool DoesViewContainField(Guid id, SPView view, SPList list)
	{
		string internalFieldName = GetInternalFieldName(id, list);
		if (internalFieldName == null)
		{
			return false;
		}
		foreach (string viewField in view.ViewFields)
		{
			if (viewField == internalFieldName)
			{
				return true;
			}
		}
		return false;
	}

	private static string GetInternalFieldName(Guid id, SPList list)
	{
		SPField fieldById = GetFieldById(id, list.Fields);
		if (fieldById != null)
		{
			return fieldById.InternalName;
		}
		foreach (SPContentType contentType in list.ContentTypes)
		{
			fieldById = GetFieldById(id, contentType.Fields);
			if (fieldById != null)
			{
				return fieldById.InternalName;
			}
		}
		return null;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static bool ContainsFieldById(Guid id, SPFieldCollection fieldColl)
	{
		if (GetFieldById(id, fieldColl) == null)
		{
			return false;
		}
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	private static SPField GetFieldById(Guid id, SPFieldCollection fieldColl)
	{
		try
		{
			return fieldColl[id];
		}
		catch (ArgumentException)
		{
			return null;
		}
	}

	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	private void Redirect()
	{
		string text = (string)ViewState["__REFERER__"];
		if (string.IsNullOrEmpty(text))
		{
			text = SPContext.Current.List.DefaultViewUrl;
		}
		SPUtility.Redirect(text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	public RatingsSettingsPage()
	{
	}
}
