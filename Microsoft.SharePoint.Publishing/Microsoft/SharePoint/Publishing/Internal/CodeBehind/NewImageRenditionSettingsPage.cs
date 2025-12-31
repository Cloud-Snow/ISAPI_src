using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class NewImageRenditionSettingsPage : BasePublishingPage
{
	private const int NewItemId = -1;

	private ImageRenditionCollection siteRenditionsCached;

	private ImageRendition editingRenditionCached;

	protected InputFormTextBox renditionNameTextbox;

	protected InputFormTextBox renditionWidthTextbox;

	protected InputFormTextBox renditionHeightTextbox;

	protected Button saveButton;

	protected int EditId
	{
		get
		{
			string value = base.Request.QueryString["Id"];
			if (!string.IsNullOrEmpty(value))
			{
				return Convert.ToInt32(value, CultureInfo.CurrentCulture);
			}
			return -1;
		}
	}

	internal ImageRenditionCollection SiteRenditions
	{
		get
		{
			if (siteRenditionsCached == null)
			{
				siteRenditionsCached = SiteImageRenditions.GetRenditions(SPContext.Current.Site.ID);
			}
			return siteRenditionsCached;
		}
	}

	internal ImageRendition EditingRendition
	{
		get
		{
			if (editingRenditionCached == null && EditId != -1)
			{
				editingRenditionCached = SiteRenditions.GetRenditionById(EditId);
			}
			return editingRenditionCached;
		}
	}

	protected bool IsEdit => EditingRendition != null;

	protected override void OnLoad(EventArgs e)
	{
		if ((base.IsPostBack || base.IsCallback) && !SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		if (!base.IsPostBack && IsEdit)
		{
			renditionNameTextbox.Text = EditingRendition.Name;
			renditionWidthTextbox.Text = ((EditingRendition.Width >= 0) ? EditingRendition.Width.ToString(CultureInfo.CurrentCulture) : string.Empty);
			renditionHeightTextbox.Text = ((EditingRendition.Height >= 0) ? EditingRendition.Height.ToString(CultureInfo.CurrentCulture) : string.Empty);
		}
	}

	protected void SaveButton_Click(object sender, EventArgs e)
	{
		ImageRenditionCollection siteRenditions = SiteRenditions;
		ImageRendition imageRendition = (IsEdit ? EditingRendition : new ImageRendition());
		string text = renditionNameTextbox.Text;
		int size = GetSize(renditionWidthTextbox.Text);
		int size2 = GetSize(renditionHeightTextbox.Text);
		imageRendition.Name = text;
		imageRendition.Width = size;
		imageRendition.Height = size2;
		if (imageRendition.IsValid)
		{
			if (!IsEdit)
			{
				siteRenditions.Add(imageRendition);
			}
			siteRenditions.Update();
			SPUtility.Redirect("ImageRenditionSettings.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
			return;
		}
		throw new SPException(Resources.GetString("ErrorCreatingImageRendition"));
	}

	private static int GetSize(string value)
	{
		value = value.Replace(" ", string.Empty);
		if (value.EndsWith("px", StringComparison.CurrentCultureIgnoreCase))
		{
			value = value.Substring(0, checked(value.Length - 2));
		}
		if (string.IsNullOrEmpty(value))
		{
			return -1;
		}
		return Convert.ToInt32(value, CultureInfo.CurrentCulture);
	}
}
