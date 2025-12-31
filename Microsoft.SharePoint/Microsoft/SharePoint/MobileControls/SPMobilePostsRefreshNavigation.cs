using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control, on the posts list page of a mobile blog site, that reloads the posts list page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobilePostsRefreshNavigation : SPMobileButtonNavigation
{
	private string m_ControlForRefresh;

	private SPMobileCategoryPicker m_CategoryPicker;

	/// <summary>Gets the URL of the page that opens when a user clicks the Refresh control, which is the current page itself, the list of all posts that the current user has permissions to see and that are in the selected category filter. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the page containing the control, which is the list of all posts, within the selected category, that the current user is allowed to see. If no category is selected, all posts that the user is allowed to see are listed.</returns>
	public override string RedirectUrl
	{
		get
		{
			if (string.IsNullOrEmpty(base.RedirectUrl))
			{
				string text = string.Empty;
				if (CategoryPicker != null)
				{
					string pageFileName = "bloghome.aspx";
					text = SPMobileUtility.GetPageUrl(pageFileName, Web);
					text = MoblogUtility.AppendViewType(text, flipViewType: false);
					SPMobileSafeSelectionList categorySelectionListControl = CategoryPicker.CategorySelectionListControl;
					if (categorySelectionListControl.Selection != null)
					{
						string allCategoriesValue = CategoryPicker.AllCategoriesValue;
						if (!allCategoriesValue.Equals(categorySelectionListControl.Selection.Value))
						{
							text = MoblogUtility.AppendCategoryQueryString(text, categorySelectionListControl.Selection.Text);
						}
					}
				}
				base.RedirectUrl = text;
			}
			return base.RedirectUrl;
		}
	}

	public override SPList List => MoblogUtility.GetPostsList(MobileContext);

	protected override bool DisplayNavigation => true;

	/// <summary>Gets or sets the ID of the control that specifies the current category of the list of posts, so that the list can be filtered by the same category when the page reloads. </summary>
	/// <returns>A <see cref="T:System.String" /> that is identical to the <see cref="P:System.Web.UI.Control.ID" /> property of the control, usually <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCategoryPicker" />, that specifies which category is being used to filter posts. </returns>
	public string ControlForRefresh
	{
		get
		{
			return m_ControlForRefresh;
		}
		set
		{
			m_ControlForRefresh = value;
		}
	}

	internal SPMobileCategoryPicker CategoryPicker
	{
		get
		{
			if (m_CategoryPicker == null)
			{
				m_CategoryPicker = FindCategoryPicker(base.MobilePage);
			}
			return m_CategoryPicker;
		}
	}

	internal SPMobileCategoryPicker FindCategoryPicker(Control parent)
	{
		Control control = null;
		foreach (Control control2 in parent.Controls)
		{
			if (control2.ID == ControlForRefresh)
			{
				control = control2;
				break;
			}
			if (control2.Controls.Count > 0)
			{
				control = FindCategoryPicker(control2);
				if (control != null)
				{
					break;
				}
			}
		}
		return control as SPMobileCategoryPicker;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsRefreshNavigation" /> class. </summary>
	public SPMobilePostsRefreshNavigation()
	{
	}
}
