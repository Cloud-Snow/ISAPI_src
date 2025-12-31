using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPPageContextInfo : SPControl
{
	private class ContextInfo
	{
		private SPWeb web;

		private string targetEnvironment;

		private string targetEnvironmentSubtype;

		private int networkId;

		private int farmId;

		private bool hasFarmProperties;

		public string webServerRelativeUrl => web.ServerRelativeUrl;

		public string webAbsoluteUrl => web.Url;

		public string siteAbsoluteUrl => web.Site.Url;

		public string siteId => web.Site.ID.ToString("B");

		public string serverRequestPath => HttpContext.Current.Request.Path;

		public string layoutsUrl => SPUtility.ContextLayoutsFolder;

		public string webId => web.ID.ToString("B");

		public string webTitle
		{
			get
			{
				if (!web.DoesUserHavePermissions(SPBasePermissions.Open))
				{
					return null;
				}
				return web.Title;
			}
		}

		public string webTemplate
		{
			get
			{
				if (!web.DoesUserHavePermissions(SPBasePermissions.Open))
				{
					return null;
				}
				return web.WebTemplateId.ToString(CultureInfo.InvariantCulture);
			}
		}

		public string tenantAppVersion => SPTenantAppUtils.GetTenantAppEtag(web);

		public bool isAppWeb => web.IsAppWeb;

		public string webLogoUrl
		{
			get
			{
				if (!string.IsNullOrEmpty(web.SiteLogoUrl))
				{
					return web.SiteLogoUrl;
				}
				return SPUtility.GetLayoutsFolder(web) + "/images/siteicon.png";
			}
		}

		public uint webLanguage => web.Language;

		public int currentLanguage => Thread.CurrentThread.CurrentUICulture.LCID;

		public string currentUICultureName => Thread.CurrentThread.CurrentUICulture.Name;

		public string currentCultureName => Thread.CurrentThread.CurrentCulture.Name;

		public string env
		{
			get
			{
				if (!hasFarmProperties)
				{
					return null;
				}
				return targetEnvironmentSubtype;
			}
		}

		public int nid
		{
			get
			{
				if (!hasFarmProperties)
				{
					return 0;
				}
				return networkId;
			}
		}

		public int fid
		{
			get
			{
				if (!hasFarmProperties)
				{
					return 0;
				}
				return farmId;
			}
		}

		public string serverTime => DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);

		public string siteClientTag => web.SiteClientTag.ToString(CultureInfo.InvariantCulture);

		public bool crossDomainPhotosEnabled => web.Site.WebApplication.CrossDomainPhotosEnabled;

		public string webUIVersion => web.UIVersion.ToString(CultureInfo.InvariantCulture);

		public string webPermMasks => SPUtility.BasePermissionsToJson(web.EffectiveBasePermissions);

		public string pageListId
		{
			get
			{
				if (!(SPContext.Current.ListId != Guid.Empty))
				{
					return null;
				}
				return SPContext.Current.ListId.ToString("B");
			}
		}

		public int pageItemId
		{
			get
			{
				if (!SPContext.IsPageDoclibItem)
				{
					return -1;
				}
				return SPContext.Current.PageItemId;
			}
		}

		public PersonalizationScope pagePersonalizationScope
		{
			get
			{
				if (web.WebPartManager != null)
				{
					return web.WebPartManager.Scope;
				}
				return PersonalizationScope.Shared;
			}
		}

		public string userId
		{
			get
			{
				if (web.CurrentUser == null)
				{
					return null;
				}
				return web.CurrentUser.ID.ToString(CultureInfo.InvariantCulture);
			}
		}

		public string userLoginName
		{
			get
			{
				string text = null;
				if (web.CurrentUser != null)
				{
					text = web.CurrentUser.LoginName;
					if (web.Site.WebApplication.UseClaimsAuthentication && SPClaimProviderManager.IsEncodedClaim(text))
					{
						SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(text);
						if (sPClaim != null)
						{
							text = sPClaim.Value;
						}
					}
				}
				return text;
			}
		}

		public string systemUserKey
		{
			get
			{
				if (web.CurrentUser == null)
				{
					return null;
				}
				return web.CurrentUser.SystemUserKey;
			}
		}

		public bool alertsEnabled
		{
			get
			{
				SPWebApplication webApplication = web.Site.WebApplication;
				if (webApplication.AlertsEnabled)
				{
					return webApplication.IsEmailServerSet;
				}
				return false;
			}
		}

		public string siteServerRelativeUrl => web.Site.ServerRelativeUrl;

		public bool allowSilverlightPrompt => web.Site.WebApplication.AllowSilverlightPrompt;

		public string themeCacheToken
		{
			get
			{
				if (!ThemingUtils.UseClientSideTheming)
				{
					return null;
				}
				return web.ThemeToken;
			}
		}

		public string themedCssFolderUrl => SPUtility.GetThemedCssFolderUrl();

		public Dictionary<string, string> themedImageFileNames => GetThemedImages();

		public bool isSiteAdmin
		{
			get
			{
				if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU24))
				{
					if (web.CurrentUser != null)
					{
						return web.CurrentUser.IsSiteAdmin;
					}
					return false;
				}
				return false;
			}
		}

		public int[] ExpFeatures
		{
			get
			{
				VariantConfigurationSnapshot defaultSnapshot = VariantConfiguration.GetDefaultSnapshot(SPContext.Current);
				return defaultSnapshot.ClientVector;
			}
		}

		public string CorrelationId => ULS.CorrelationGetVisibleID().ToString();

		public ContextInfo(SPWeb web)
		{
			this.web = web;
			InitFarmProperties();
		}

		private void InitFarmProperties()
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("TryGetGridInformation from SPFarm.Local", TaggingUtilities.ReserveTag(6899422u), TaggingUtilities.ReserveTag(6899423u), TaggingUtilities.ReserveTag(6899424u));
			try
			{
				hasFarmProperties = SPUtility.TryGetGridInformation(SPFarm.Local, out targetEnvironment, out targetEnvironmentSubtype, out networkId, out farmId);
				hasFarmProperties = hasFarmProperties && !string.IsNullOrEmpty(targetEnvironment) && targetEnvironment.Equals("DataCenter", StringComparison.OrdinalIgnoreCase);
				sPReliabilityMonitor.Success();
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(ex.ToString());
				throw;
			}
		}

		private Dictionary<string, string> GetThemedImages()
		{
			if (!string.IsNullOrEmpty(themedCssFolderUrl))
			{
				StringCollection stringCollection = new StringCollection();
				StringCollection stringCollection2 = new StringCollection();
				HashSet<string> addedThemedImages = new HashSet<string>();
				HashSet<string> addedThemedImages2 = new HashSet<string>();
				AddImageToCollection(stringCollection, "spcommon.png", addedThemedImages);
				AddImageToCollection(stringCollection, "ellipsis.11x11x32.png", addedThemedImages);
				AddImageToCollection(stringCollection, "O365BrandSuite.95x30x32.png", addedThemedImages);
				AddImageToCollection(stringCollection, "socialcommon.png", addedThemedImages);
				AddImageToCollection(stringCollection, "spnav.png", addedThemedImages);
				SPWebPartManager webPartManager = web.WebPartManager;
				WebPartCollection webPartCollection = null;
				if (webPartManager != null)
				{
					webPartCollection = webPartManager.WebParts;
				}
				if (webPartCollection != null)
				{
					for (int i = 0; i < webPartCollection.Count; i++)
					{
						if (webPartCollection[i] is Microsoft.SharePoint.WebPartPages.WebPart webPart)
						{
							AddWebpartThemedImagesToCollection(stringCollection, webPart.GetThemedImages(), addedThemedImages);
							AddWebpartThemedImagesToCollection(stringCollection2, webPart.GetThemedLocalizedImages(), addedThemedImages2);
						}
					}
				}
				return GenerateThemedImages(stringCollection, stringCollection2);
			}
			return null;
		}

		private static void AddImageToCollection(StringCollection themedImages, string imageToAdd, HashSet<string> addedThemedImages)
		{
			if (themedImages != null && (addedThemedImages == null || !addedThemedImages.Contains(imageToAdd)))
			{
				themedImages.Add(imageToAdd);
				addedThemedImages?.Add(imageToAdd);
			}
		}

		private static void AddWebpartThemedImagesToCollection(StringCollection themedImages, string[] webpartThemedImagesToAdd, HashSet<string> addedThemedImages)
		{
			if (webpartThemedImagesToAdd != null)
			{
				foreach (string imageToAdd in webpartThemedImagesToAdd)
				{
					AddImageToCollection(themedImages, imageToAdd, addedThemedImages);
				}
			}
		}

		private static Dictionary<string, string> GenerateThemedImages(StringCollection StandardImageFileNames, StringCollection LocalizedImageFileNames)
		{
			Dictionary<string, string> dictionary = null;
			bool flag = StandardImageFileNames != null && StandardImageFileNames.Count > 0;
			bool flag2 = LocalizedImageFileNames != null && LocalizedImageFileNames.Count > 0;
			if (flag || flag2)
			{
				dictionary = new Dictionary<string, string>();
				if (flag)
				{
					GenerateThemedImageEntry(StandardImageFileNames, SPUtility.ContextImagesRoot, dictionary);
				}
				if (flag2)
				{
					GenerateThemedImageEntry(LocalizedImageFileNames, SPUtility.LocalizedContextImagesRoot, dictionary);
				}
			}
			return dictionary;
		}

		private static void GenerateThemedImageEntry(StringCollection ThemedImageFileNames, string ImageRootPath, Dictionary<string, string> themedImages)
		{
			if (ThemedImageFileNames == null || ThemedImageFileNames.Count == 0 || string.IsNullOrEmpty(ImageRootPath) || themedImages == null)
			{
				return;
			}
			StringEnumerator enumerator = ThemedImageFileNames.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					int num = current.LastIndexOf('.');
					if (num > 0)
					{
						string themeKey = current.Substring(0, num);
						themedImages.Add(current, SPUtility.GetThemedImageFileName(ImageRootPath + current, themeKey));
					}
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
	}

	public static string Script => GetPageContextInfoJs();

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Page != null && Page.Form != null)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), GetType().Name, GetPageContextInfoJs(), addScriptTags: true);
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		if (Page.Form == null)
		{
			writer.AddAttribute("type", "text/javascript");
			writer.RenderBeginTag("script");
			writer.Write(GetPageContextInfoJs());
			writer.RenderEndTag();
		}
	}

	internal static string GetPageContextInfoJs()
	{
		if (SPContext.Current != null)
		{
			StringBuilder stringBuilder = new StringBuilder("var _spPageContextInfo=", 2048);
			GetPageContextInfoJson(stringBuilder);
			stringBuilder.Append(";_spPageContextInfo.updateFormDigestPageLoaded=new Date(_spPageContextInfo.serverTime);_spPageContextInfo.clientServerTimeDelta=new Date(_spPageContextInfo.serverTime)-new Date();");
			stringBuilder.Append("if(typeof(define)=='function'){define('SPPageContextInfo',[],function(){return _spPageContextInfo;});}");
			return stringBuilder.ToString();
		}
		return string.Empty;
	}

	private static bool GetPageContextInfoJson(StringBuilder sb)
	{
		if (SPContext.Current != null)
		{
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			javaScriptSerializer.Serialize(new ContextInfo(SPContext.Current.Web), sb);
			return true;
		}
		return false;
	}
}
