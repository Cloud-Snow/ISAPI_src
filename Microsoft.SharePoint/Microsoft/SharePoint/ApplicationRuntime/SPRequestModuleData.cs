using System;
using System.Collections;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Web;
using System.Web.Hosting;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.ApplicationRuntime;

internal class SPRequestModuleData
{
	private class SPFileNotFoundVirtualFile : SPVirtualFile
	{
		internal override bool IsLocalFile
		{
			get
			{
				string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
				throw new FileNotFoundException(message);
			}
		}

		internal SPFileNotFoundVirtualFile(string virtualPath)
			: base(virtualPath)
		{
		}

		internal override string GetVirtualPathProviderCacheKey(HttpContext context, SPRequestModuleData basicRequestData)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		internal override string GetVirtualPathProviderFileHash(HttpContext context, SPRequestModuleData requestData)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		internal override PageParserSettings GetEffectivePageParserSettings(HttpContext context, SPRequestModuleData basicRequestData, out SafeControls safeControls, out string cacheKeyParam, out bool isAppWeb)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		internal override string GetFileCacheKey(HttpContext context, SPRequestModuleData basicRequestData)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		internal override string GetFileHash(HttpContext context, SPRequestModuleData basicRequestData)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		internal override ICollection GetDirectDependencies(HttpContext context, SPRequestModuleData basicRequestData)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		internal override ICollection GetChildDependencies(HttpContext context, SPRequestModuleData basicRequestData)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		internal override void EnsureContentFetched(HttpContext context, SPRequestModuleData requestData)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}

		public override Stream Open()
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", base.VirtualPath);
			throw new FileNotFoundException(message);
		}
	}

	private Uri _siteUrl;

	private IntPtr _userToken = IntPtr.Zero;

	private SPDatabaseFile _requestedFile;

	private long _bytes;

	private HybridDictionary _dictFiles;

	private HybridDictionary _dictDirs;

	private bool _dynamicWebPartsLoaded;

	internal Uri SiteUrl
	{
		get
		{
			return _siteUrl;
		}
		set
		{
			_siteUrl = value;
		}
	}

	internal long Bytes => _bytes;

	internal SPDatabaseFile RequestedFile => _requestedFile;

	internal IntPtr UserToken => _userToken;

	internal bool DynamicWebPartsLoaded
	{
		get
		{
			return _dynamicWebPartsLoaded;
		}
		set
		{
			_dynamicWebPartsLoaded = value;
		}
	}

	internal SPRequestModuleData(IntPtr userToken, Uri siteUrl)
	{
		_userToken = userToken;
		_siteUrl = siteUrl;
	}

	internal static SPRequestModuleData GetRequestData(HttpContext context, string virtualPath, bool allowCreate)
	{
		SPRequestModuleData sPRequestModuleData = null;
		if (context != null)
		{
			sPRequestModuleData = (SPRequestModuleData)context.Items[typeof(SPRequestModuleData)];
		}
		if (allowCreate && sPRequestModuleData == null)
		{
			if (context != null && context.Request != null)
			{
				IntPtr token = context.Request.LogonUserIdentity.Token;
				Uri vTIRequestUrl = SPGlobal.GetVTIRequestUrl(context.Request, null);
				sPRequestModuleData = new SPRequestModuleData(token, vTIRequestUrl);
				context.Items[typeof(SPRequestModuleData)] = sPRequestModuleData;
			}
			else
			{
				sPRequestModuleData = null;
			}
		}
		return sPRequestModuleData;
	}

	internal void GetFileForRequest(HttpContext context, SPWeb web, bool exclusion, string virtualPath)
	{
		SPSite site = web.Site;
		bool isAppWeb;
		bool fGhostedPage;
		Guid docId;
		uint docVersion;
		string timeLastModified;
		SPFileLevel spLevel;
		string masterPageUrl;
		string customMasterPageUrl;
		string webUrl;
		string siteUrl;
		Guid siteId;
		object buildDependencySetData;
		SPWebPartCollectionInitialState initialState;
		string siteRoot;
		string redirectUrl;
		object oMultipleMeetingDoclibRootFolders;
		bool objectIsList;
		Guid listId;
		string text = FetchWebPartPageInformationForInit(context, web, mainFileRequest: true, virtualPath, impersonate: false, out isAppWeb, out fGhostedPage, out docId, out docVersion, out timeLastModified, out spLevel, out masterPageUrl, out customMasterPageUrl, out webUrl, out siteUrl, out siteId, out buildDependencySetData, out initialState, out siteRoot, out redirectUrl, out oMultipleMeetingDoclibRootFolders, out objectIsList, out listId, out _bytes);
		if (redirectUrl != null)
		{
			string text2 = null;
			if (context != null)
			{
				text2 = context.Request.Url.Query;
			}
			if (!string.IsNullOrEmpty(text2))
			{
				SPUtility.Redirect(redirectUrl, SPRedirectFlags.Static, context, HttpUtility.UrlDecode(text2.Substring(1)));
			}
			else
			{
				SPUtility.Redirect(redirectUrl, SPRedirectFlags.Static, context);
			}
		}
		if (oMultipleMeetingDoclibRootFolders != null)
		{
			string strPageOwningListId = null;
			if (objectIsList)
			{
				strPageOwningListId = listId.ToString("B").ToUpper(CultureInfo.InvariantCulture);
			}
			web.MeetingInformation.SetMultipleMeetingDoclibRootFolders((object[,])oMultipleMeetingDoclibRootFolders, strPageOwningListId);
		}
		site.ServerRelativeUrlInternal = siteRoot;
		site.SiteId = siteId;
		if (text != null)
		{
			_requestedFile = new SPDatabaseFile(virtualPath, isAppWeb, accessDenied: false, fGhostedPage, docId, docVersion, timeLastModified, spLevel, masterPageUrl, customMasterPageUrl, webUrl, siteUrl, siteId, web.SafeControls, SafeModeSettings.GetPageParserSettings(virtualPath), text, buildDependencySetData, initialState);
			AddFileToRequestCache(_requestedFile);
			Utility.SetThreadCulture(web);
			SPControl.SetCookieParameters(context, web);
		}
	}

	internal SPSite GetSiteForRequestFile()
	{
		return SPControl.GetContextSite(HttpContext.Current);
	}

	internal SPWeb GetWebForRequestFile()
	{
		return SPControl.GetContextWeb(HttpContext.Current);
	}

	internal SPVirtualDirectory GetDirectory(HttpContext context, string path)
	{
		if (path.Length > 1)
		{
			char c = path[path.Length - 1];
			if (c == '/')
			{
				path = path.Substring(0, path.Length - 1);
			}
		}
		string key = path;
		if (_dictDirs == null)
		{
			_dictDirs = new HybridDictionary(caseInsensitive: false);
		}
		SPVirtualDirectory sPVirtualDirectory = (SPVirtualDirectory)_dictDirs[key];
		if (sPVirtualDirectory == null)
		{
			sPVirtualDirectory = new SPVirtualDirectory(path);
			_dictDirs[key] = sPVirtualDirectory;
		}
		return sPVirtualDirectory;
	}

	internal bool DirectoryExists(HttpContext context, string path)
	{
		return GetDirectory(context, path)?.Exists ?? false;
	}

	internal bool FileExists(HttpContext context, string path)
	{
		VirtualFile webPartPageData = GetWebPartPageData(context, path, throwIfFileNotFound: false);
		if (webPartPageData != null)
		{
			return true;
		}
		return false;
	}

	internal SPVirtualFile GetWebPartPageData(HttpContext context, string path, bool throwIfFileNotFound)
	{
		SPVirtualFile sPVirtualFile = null;
		if (IsValidVirtualPath(path))
		{
			sPVirtualFile = GetFileFromRequestCache(path);
			if (sPVirtualFile == null)
			{
				if (SPRequestModule.IsExcludedPath(path))
				{
					SPLocalFile sPLocalFile = new SPLocalFile(path, HostingEnvironment.MapPath(path));
					if (sPLocalFile.Exists)
					{
						AddFileToRequestCache(sPLocalFile);
						sPVirtualFile = sPLocalFile;
					}
				}
				else
				{
					bool isAppWeb;
					bool fGhostedPage;
					Guid docId;
					uint docVersion;
					string timeLastModified;
					SPFileLevel level;
					string masterpageUrl;
					string customMasterPageUrl;
					string webUrl;
					string siteUrl;
					Guid siteId;
					object buildDependencySetData;
					string text = FetchWebPartPageInformation(context, path, impersonate: true, out isAppWeb, out fGhostedPage, out docId, out docVersion, out timeLastModified, out level, out masterpageUrl, out customMasterPageUrl, out webUrl, out siteUrl, out siteId, out buildDependencySetData);
					SPWeb webForRequestFile = GetWebForRequestFile();
					SafeControls safeControls = null;
					if (webForRequestFile != null)
					{
						safeControls = webForRequestFile.SafeControls;
					}
					sPVirtualFile = ((text != null && safeControls != null) ? ((SPVirtualFile)new SPDatabaseFile(path, isAppWeb, accessDenied: false, fGhostedPage, docId, docVersion, timeLastModified, level, masterpageUrl, customMasterPageUrl, webUrl, siteUrl, siteId, safeControls, SafeModeSettings.GetPageParserSettings(path), text, buildDependencySetData, null)) : ((SPVirtualFile)new SPFileNotFoundVirtualFile(path)));
					AddFileToRequestCache(sPVirtualFile);
				}
			}
			else if (sPVirtualFile is SPDatabaseFile)
			{
				SPDatabaseFile sPDatabaseFile = sPVirtualFile as SPDatabaseFile;
				if (sPDatabaseFile.AccessDenied)
				{
					UnauthorizedAccessException ex = new UnauthorizedAccessException();
					SPGlobal.HandleUnauthorizedAccessException(ex);
					throw ex;
				}
			}
			if (sPVirtualFile is SPFileNotFoundVirtualFile)
			{
				sPVirtualFile = null;
			}
		}
		if (sPVirtualFile == null && throwIfFileNotFound)
		{
			string message = SPResource.GetString("FileNotFoundExceptionMessage", path);
			throw new FileNotFoundException(message);
		}
		return sPVirtualFile;
	}

	internal string FetchWebPartPageInformation(HttpContext context, string path, bool impersonate, out bool isAppWeb, out bool fGhostedPage, out Guid docId, out uint docVersion, out string timeLastModified, out SPFileLevel level, out string masterpageUrl, out string customMasterPageUrl, out string webUrl, out string siteUrl, out Guid siteId, out object buildDependencySetData)
	{
		SPWebPartCollectionInitialState initialState;
		string siteRoot;
		string redirectUrl;
		object oMultipleMeetingDoclibRootFolders;
		bool objectIsList;
		Guid listId;
		long bytes;
		return FetchWebPartPageInformationForInit(context, null, mainFileRequest: false, path, impersonate, out isAppWeb, out fGhostedPage, out docId, out docVersion, out timeLastModified, out level, out masterpageUrl, out customMasterPageUrl, out webUrl, out siteUrl, out siteId, out buildDependencySetData, out initialState, out siteRoot, out redirectUrl, out oMultipleMeetingDoclibRootFolders, out objectIsList, out listId, out bytes);
	}

	internal static bool IsValidVirtualPath(string path)
	{
		if (path == null || path.Length < 1)
		{
			return false;
		}
		if (path[0] != '/' || path.IndexOf('?') >= 0)
		{
			return false;
		}
		return true;
	}

	private void AddFileToRequestCache(SPVirtualFile file)
	{
		if (_dictFiles == null)
		{
			_dictFiles = new HybridDictionary(caseInsensitive: false);
		}
		string virtualPathLookupKey = file.VirtualPathLookupKey;
		if (!_dictFiles.Contains(virtualPathLookupKey))
		{
			_dictFiles[file.VirtualPathLookupKey] = file;
		}
	}

	private SPVirtualFile GetFileFromRequestCache(string virtualPath)
	{
		if (_dictFiles == null)
		{
			_dictFiles = new HybridDictionary(caseInsensitive: false);
		}
		return _dictFiles[virtualPath.ToUpperInvariant()] as SPVirtualFile;
	}

	private string FetchWebPartPageInformationForInit(HttpContext context, SPWeb spweb, bool mainFileRequest, string path, bool impersonate, out bool isAppWeb, out bool fGhostedPage, out Guid docId, out uint docVersion, out string timeLastModified, out SPFileLevel spLevel, out string masterPageUrl, out string customMasterPageUrl, out string webUrl, out string siteUrl, out Guid siteId, out object buildDependencySetData, out SPWebPartCollectionInitialState initialState, out string siteRoot, out string redirectUrl, out object oMultipleMeetingDoclibRootFolders, out bool objectIsList, out Guid listId, out long bytes)
	{
		bool flag = false;
		string text = null;
		fGhostedPage = false;
		isAppWeb = false;
		docId = Guid.Empty;
		docVersion = 0u;
		timeLastModified = string.Empty;
		spLevel = SPFileLevel.Published;
		masterPageUrl = string.Empty;
		customMasterPageUrl = string.Empty;
		webUrl = string.Empty;
		siteUrl = string.Empty;
		buildDependencySetData = null;
		initialState = null;
		siteRoot = null;
		siteId = Guid.Empty;
		redirectUrl = null;
		oMultipleMeetingDoclibRootFolders = null;
		objectIsList = false;
		listId = Guid.Empty;
		bytes = 0L;
		try
		{
			SPWeb sPWeb = null;
			Uri uri = new Uri(SiteUrl, path);
			if (spweb == null && !mainFileRequest)
			{
				sPWeb = GetWebForRequestFile();
				if (sPWeb != null)
				{
					spweb = new SPWeb(sPWeb.Site, uri.ToString(), bExactWebUrl: false);
					flag = true;
				}
			}
			PageView requestedView = SPWeb.PageViewFromUri(SiteUrl, HttpContext.Current);
			SecurityContext securityContext = null;
			if (spweb != null)
			{
				byte level;
				uint dependencyCount;
				object buildDependencies;
				try
				{
					try
					{
						if (impersonate)
						{
							securityContext = SecurityContext.Impersonate(UserToken);
						}
						text = spweb.GetWebPartPageContent(uri, 0, requestedView, context, forRender: true, includeHidden: false, mainFileRequest, fetchDependencyInformation: true, out fGhostedPage, out siteRoot, out siteId, out bytes, out docId, out docVersion, out timeLastModified, out level, out buildDependencySetData, out dependencyCount, out buildDependencies, out initialState, out oMultipleMeetingDoclibRootFolders, out redirectUrl, out objectIsList, out listId);
					}
					finally
					{
						securityContext?.Dispose();
					}
				}
				catch
				{
					throw;
				}
				if (text != null)
				{
					if (!mainFileRequest && sPWeb.IsAppWeb && !spweb.ID.Equals(sPWeb.ID))
					{
						string s = SPResource.GetString("FileDependencyNotAllowedForAppWeb", uri, sPWeb.Site.DefaultPageUrl);
						throw new WebPartPageUserException(s);
					}
					webUrl = spweb.ServerRelativeUrl;
					isAppWeb = spweb.IsAppWeb;
					siteUrl = spweb.Site.ServerRelativeUrl;
					masterPageUrl = spweb.MasterUrl;
					customMasterPageUrl = spweb.CustomMasterUrl;
					spLevel = (SPFileLevel)level;
					int compatibilityLevel = spweb.Site.CompatibilityLevel;
					LoadFilesFromDependendencyInformation(dependencyCount, siteId, siteUrl, compatibilityLevel, spweb.SafeControls, (object[,])buildDependencies);
				}
			}
		}
		finally
		{
			if (flag)
			{
				spweb?.Close();
			}
		}
		return text;
	}

	internal void LoadFilesFromDependendencyInformation(uint dependencyCount, Guid siteId, string siteUrl, int compatibilityLevel, SafeControls safeControls, object[,] buildDependencies)
	{
		if (buildDependencies == null || dependencyCount < 1)
		{
			return;
		}
		for (int i = 0; i < dependencyCount; i++)
		{
			string virtualPath = buildDependencies[0, i] as string;
			if (GetFileFromRequestCache(virtualPath) != null)
			{
				continue;
			}
			bool isAppWeb = false;
			bool accessDenied = (bool)buildDependencies[1, i];
			string webUrl = (string)buildDependencies[2, i];
			string text = (string)buildDependencies[3, i];
			string text2 = (string.IsNullOrEmpty(text) ? null : SPUtility.GetVersionedGenericSetupPath(Path.Combine("Template", text), compatibilityLevel));
			string timeLastModified = (string)buildDependencies[5, i];
			string masterPageUrl = (string)buildDependencies[6, i];
			string customMasterPageUrl = (string)buildDependencies[7, i];
			uint docVersion = (uint)buildDependencies[8, i];
			byte[] b = (byte[])buildDependencies[9, i];
			object buildDependencySetData = buildDependencies[10, i];
			byte[] array = (byte[])buildDependencies[11, i];
			if (array.Length > 0)
			{
				Guid g = new Guid(array);
				if (!Guid.Empty.Equals(g))
				{
					isAppWeb = true;
				}
			}
			Guid docId = new Guid(b);
			bool fGhostedPage;
			string pageContent;
			if (text2 != null)
			{
				fGhostedPage = true;
				pageContent = text2;
			}
			else
			{
				pageContent = null;
				fGhostedPage = false;
			}
			SPDatabaseFile file = new SPDatabaseFile(virtualPath, isAppWeb, accessDenied, fGhostedPage, docId, docVersion, timeLastModified, SPFileLevel.Published, masterPageUrl, customMasterPageUrl, webUrl, siteUrl, siteId, safeControls, SafeModeSettings.GetPageParserSettings(virtualPath), pageContent, buildDependencySetData, null);
			AddFileToRequestCache(file);
		}
	}
}
