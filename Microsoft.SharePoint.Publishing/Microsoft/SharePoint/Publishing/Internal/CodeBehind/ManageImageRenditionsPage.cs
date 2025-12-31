using System;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ManageImageRenditionsPage : BasePublishingPage, ICallbackEventHandler
{
	private const string ImageUrlQueryString = "ImageUrl";

	private const string EditLinkString = "EditImageRendition.aspx?ImageUrl={0}&RenditionID={1}{2}";

	private const string ImageUrlString = "{0}?RenditionID={1}";

	protected Repeater renditionsRepeater;

	protected SPPageStatusSetter pageStatus;

	private bool hasRenditions;

	private string imageUrl;

	private SPFile imageFile;

	private bool canEditImageLoaded;

	private bool canEditImage;

	private SPFile ImageFile
	{
		get
		{
			if (imageFile == null)
			{
				imageFile = base.Web.GetFile(imageUrl);
			}
			return imageFile;
		}
	}

	protected bool SiteHasRenditions => hasRenditions;

	protected static bool IsBlobCacheEnabled
	{
		get
		{
			BlobCache blobCache = BlobCache.CurrentBlobCache();
			if (blobCache != null && blobCache.EnabledPerConfig)
			{
				return blobCache.IsValid;
			}
			return false;
		}
	}

	protected bool CanEditImage
	{
		get
		{
			if (!canEditImageLoaded)
			{
				canEditImageLoaded = true;
				canEditImage = ImageFile?.Item.DoesUserHavePermissions(SPBasePermissions.EditListItems) ?? false;
			}
			return canEditImage;
		}
	}

	protected string ImageETag => ImageFile.ETag;

	protected string SourceUrl
	{
		get
		{
			SPUtility.DetermineRedirectUrl(base.Web.Url, SPRedirectFlags.UseSource, HttpContext.Current, null, out var urlRedirect);
			return urlRedirect ?? base.Web.Url;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		ScriptLink.RegisterOnDemand(this, Page, "SP.UI.Dialog.js", localizable: false);
		imageUrl = base.Request.QueryString["ImageUrl"];
		if (string.IsNullOrEmpty(imageUrl) || !Uri.TryCreate(imageUrl, UriKind.Relative, out var _))
		{
			throw new SPException(Resources.GetString("ErrorInvalidImageUrl"));
		}
		if (!base.IsPostBack)
		{
			SPFile sPFile = ImageFile;
			if (sPFile == null || !sPFile.Exists)
			{
				throw new SPException(Resources.GetString("ErrorInvalidImageUrl"));
			}
			bool flag = sPFile.RequiresCheckout && (sPFile.CheckedOutByUser == null || sPFile.CheckedOutByUser.ID != base.Web.CurrentUser.ID);
			string scriptLiteralToEncode = null;
			if (flag && sPFile.CheckedOutByUser != null && sPFile.CheckedOutByUser.ID != base.Web.CurrentUser.ID)
			{
				scriptLiteralToEncode = sPFile.CheckedOutByUser.LoginName;
			}
			string script = string.Format(CultureInfo.CurrentCulture, "var needsCheckout={0}; var currentUserCheckout='{1}';", new object[2]
			{
				flag ? "true" : "false",
				SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode)
			});
			SPPageContentManager.RegisterStartupScript(this, typeof(ManageImageRenditionsPage), "CheckoutData", script);
			base.Title = string.Format(CultureInfo.CurrentCulture, Resources.GetString("ManageImageRenditionsTitle"), new object[1] { sPFile.Name });
			ImageRenditionCollection renditionsCached = SiteImageRenditions.GetRenditionsCached(SPContext.Current.Site.ID);
			hasRenditions = renditionsCached.Count > 0;
			ImageRendition[] array = renditionsCached.ToArray();
			Array.Sort(array, (ImageRendition r1, ImageRendition r2) => checked((r2.Width <= 0 && r1.Width <= 0) ? (r1.Height - r2.Height) : (r1.Width - r2.Width)));
			renditionsRepeater.DataSource = array;
			renditionsRepeater.DataBind();
		}
	}

	protected string GetEditLink(object id)
	{
		return string.Format(CultureInfo.CurrentCulture, "EditImageRendition.aspx?ImageUrl={0}&RenditionID={1}{2}", new object[3]
		{
			HttpUtility.UrlEncode(imageUrl),
			id,
			"&IsDlg=1" + ((!base.IsDialogMode) ? "&DlgClose=1" : string.Empty)
		});
	}

	protected string GetImageUrl(object id)
	{
		return string.Format(CultureInfo.CurrentCulture, "{0}?RenditionID={1}", new object[2]
		{
			SPUtility.GetFullUrl(base.Site, imageUrl),
			id
		});
	}

	protected static string GetRenditionInfo(object rendition, string property)
	{
		return ImageRendition.GetPropertyValue(rendition, property);
	}

	public void RaiseCallbackEvent(string eventArgument)
	{
	}

	public string GetCallbackResult()
	{
		try
		{
			SPFile sPFile = ImageFile;
			if (sPFile.RequiresCheckout && sPFile.CheckedOutByUser == null)
			{
				sPFile.CheckOut();
			}
		}
		catch (Exception ex)
		{
			return ex.Message;
		}
		return null;
	}
}
