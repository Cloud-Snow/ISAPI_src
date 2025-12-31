using System;
using System.Collections;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Xsl;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents the BaseXsltData Web Part.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class BaseXsltDataWebPart : WebPart
{
	internal class FormUrlCollection
	{
		internal string DisplayFormUrl { get; private set; }

		internal string DisplayFormUrl_HtmlUrlAttributeEncoded { get; private set; }

		internal string EditFormUrl { get; private set; }

		internal string NewFormUrl { get; private set; }

		internal string NewFormUrl_Encoded { get; private set; }

		internal FormUrlCollection(string prefix, string suffix, string listName, string rootFolder)
		{
			DisplayFormUrl = SPHttpUtility.UrlPathEncode(prefix + "4&ListId=" + SPEncode.UrlEncode(listName), allowHashParameter: true);
			DisplayFormUrl_HtmlUrlAttributeEncoded = SPHttpUtility.HtmlUrlAttributeEncode(DisplayFormUrl);
			EditFormUrl = SPHttpUtility.UrlPathEncode(prefix + "6&ListId=" + SPEncode.UrlEncode(listName), allowHashParameter: true);
			NewFormUrl = SPHttpUtility.UrlPathEncode(prefix + "8&ListId=" + SPEncode.UrlEncode(listName) + suffix, allowHashParameter: true);
			NewFormUrl_Encoded = prefix + "8&ListId=" + SPEncode.UrlEncode(listName) + "&RootFolder=" + SPEncode.UrlEncode(rootFolder);
		}
	}

	internal const string _previousNameValuesFromClickParameter = "PreviousNameValuesFromClick";

	internal const string _previousConnectionNameFromClickParameter = "PreviousConnectionNameFromClick";

	private static readonly string mapToIconUrl = "\\docicon.xml";

	private string _strMapPath;

	protected internal string _pagePath;

	internal string _listName;

	internal SPViewFlags _viewflags;

	internal string _displayname;

	internal string _default;

	internal Hashtable _receivedConsumers = new Hashtable();

	internal NameValueCollection _userEmails;

	internal NameValueCollection _userLogins;

	internal NameValueCollection _userIDs;

	internal PageContentManager _pageContentManager;

	private NameValueCollection _formUrl;

	private FormUrlCollection m_formUrls;

	/// <summary>Gets a value that indicates whether the user has special privileges on the Web Part.</summary>
	public abstract bool IsPrivilegedUser { get; }

	internal abstract SPList SPList { get; set; }

	protected virtual SPView ContextView => null;

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal string StrMapPath
	{
		[RegistryPermission(SecurityAction.Assert, Read = "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions\\15.0")]
		get
		{
			int desiredPathVersion = ((SPList != null) ? SPList.ParentWeb.Site.CompatibilityLevel : SPUtility.ContextCompatibilityLevel);
			if (_strMapPath == null)
			{
				_strMapPath = SPUtility.GetVersionedGenericSetupPath("template\\xml", desiredPathVersion) + mapToIconUrl;
			}
			return _strMapPath;
		}
	}

	internal string ListRootFolder
	{
		get
		{
			if (SPList != null)
			{
				return SPList.RootFolder.Url;
			}
			return string.Empty;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal NameValueCollection FormUrl
	{
		get
		{
			if (_formUrl == null)
			{
				_formUrl = new NameValueCollection();
			}
			return _formUrl;
		}
		set
		{
			_formUrl = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal NameValueCollection UserIDs
	{
		get
		{
			if (_userIDs == null)
			{
				InitializeUserTable();
			}
			return _userIDs;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal NameValueCollection UserEmails
	{
		get
		{
			if (_userEmails == null)
			{
				InitializeUserTable();
			}
			return _userEmails;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	internal NameValueCollection UserLogins
	{
		get
		{
			if (_userLogins == null)
			{
				InitializeUserTable();
			}
			return _userLogins;
		}
	}

	public virtual bool IsGhosted => false;

	internal string ViewForContextInfo
	{
		get
		{
			if (ContextView != null)
			{
				return "{" + ContextView.ID.ToString().ToUpperInvariant() + "}";
			}
			if (base.StorageKey.Equals(Guid.Empty))
			{
				if (ID != null)
				{
					return "{" + ID.ToString().ToUpperInvariant() + "}";
				}
				return string.Empty;
			}
			return "{" + base.StorageKey.ToString().ToUpperInvariant() + "}";
		}
	}

	internal string ViewTitleForContextInfo
	{
		get
		{
			if (ContextView != null)
			{
				return ContextView.Title;
			}
			return string.Empty;
		}
	}

	internal string ListUrlDirForContextInfo
	{
		get
		{
			string text = base.Web.ServerRelativeUrl.TrimEnd('/');
			string listRootFolder = ListRootFolder;
			return SPEncode.UrlEncodeAsUrl(text + "/" + listRootFolder);
		}
	}

	private SPWeb CurrentWeb
	{
		get
		{
			if (SPList != null && SPList.ParentWeb != null)
			{
				return SPList.ParentWeb;
			}
			return base.Web;
		}
	}

	internal string HttpPathForContextInfo => SPHttpUtility.UrlPathEncode(CurrentWeb.Url + "/_vti_bin/owssvr.dll?CS=65001", allowHashParameter: true);

	internal string HttpRootForContextInfo => SPHttpUtility.UrlPathEncode(CurrentWeb.Url, allowHashParameter: true);

	internal string ImagesPathForContextInfo => SPUtility.GetWebLayoutsFolder(base.Web) + "images/";

	internal FormUrlCollection FormUrls
	{
		get
		{
			if (this is XsltListViewWebPart xsltListViewWebPart && m_formUrls == null)
			{
				string listItemDisplayFormPrefix = SPUtility.GetListItemDisplayFormPrefix(CurrentWeb);
				string suffix = "&RootFolder=" + xsltListViewWebPart.RootFolder;
				m_formUrls = new FormUrlCollection(listItemDisplayFormPrefix, suffix, _listName, xsltListViewWebPart.RootFolder);
			}
			return m_formUrls;
		}
	}

	internal abstract void RecordNameValuesFromClick(string nameValuesString);

	internal bool IsGuid(string szGuid)
	{
		bool result = false;
		if (szGuid.Length != 38)
		{
			return result;
		}
		string[] array = szGuid.Split(new char[1] { '-' }, 5);
		if (array.Length != 5)
		{
			return result;
		}
		if (array[0] == null || array[1] == null || array[2] == null || array[3] == null || array[4] == null)
		{
			return result;
		}
		if (!array[0].StartsWith("{"))
		{
			return result;
		}
		if (!array[4].EndsWith("}"))
		{
			return result;
		}
		if (array[0].Length != 9 || array[1].Length != 4 || array[2].Length != 4 || array[3].Length != 4 || array[4].Length != 13)
		{
			return result;
		}
		return true;
	}

	/// <summary>Returns a value that indicates whether the View Flag property differs from its default value.</summary>
	public bool ShouldSerializeViewFlag()
	{
		return _viewflags != SPViewFlags.Unknown;
	}

	/// <summary>Returns a value that indicates whether the Display Name property differs from its default value.</summary>
	public bool ShouldSerializeDisplayName()
	{
		if (_displayname != null)
		{
			return _displayname.Length != 0;
		}
		return false;
	}

	public bool ShouldSerializeDefault()
	{
		if (_default != null)
		{
			return _default.Length != 0;
		}
		return false;
	}

	/// <summary>Returns a value that indicates whether the List Name property differs from its default value.</summary>
	public bool ShouldSerializeListName()
	{
		if (_listName != null)
		{
			return base.SerializeAll;
		}
		return false;
	}

	internal virtual bool IsMondoCAMLWebPart()
	{
		if (_viewflags != SPViewFlags.Unknown)
		{
			return SPViewFlags.None != _viewflags;
		}
		return false;
	}

	internal void InitializeUserTable()
	{
		if (base.Web == null)
		{
			return;
		}
		_userIDs = new NameValueCollection();
		_userEmails = new NameValueCollection();
		_userLogins = new NameValueCollection();
		if (SPUtilityInternal.IsUserAuthenticated)
		{
			SPUserCollection allUsers = base.Web.AllUsers;
			int count = allUsers.Count;
			for (int i = 0; i < count; i++)
			{
				SPUser sPUser = allUsers[i];
				_userIDs[sPUser.Name] = sPUser.ID.ToString(CultureInfo.InvariantCulture);
				_userEmails[sPUser.Name] = sPUser.Email;
				_userLogins[sPUser.Name] = sPUser.LoginName;
			}
		}
	}

	private bool AreConsumerNameValuesRead(string consumersIds)
	{
		if (consumersIds.Length == 0)
		{
			return false;
		}
		string[] array = consumersIds.Split('#');
		if (array.Length == 0)
		{
			return false;
		}
		for (int i = 0; i < array.Length; i++)
		{
			if (_receivedConsumers.Contains(array[i]))
			{
				return true;
			}
			_receivedConsumers[array[i]] = array[i];
		}
		return false;
	}

	internal string RecordConnectCommand(string commandExpr, bool save)
	{
		string[] array = commandExpr.Split('*');
		if (array.Length != 2)
		{
			return string.Empty;
		}
		if (!AreConsumerNameValuesRead(array[0]))
		{
			if (save)
			{
				InvalidateConnecteeViewState(null);
				ViewState["PreviousConnectionNameFromClick"] = array[0];
				ViewState["PreviousNameValuesFromClick"] = array[1];
			}
			RecordNameValuesFromClick(array[1]);
		}
		return array[0];
	}

	/// <param name="mapAlreadySeen"></param>
	protected virtual void InvalidateConnecteeViewState(Hashtable mapAlreadySeen)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected internal override bool RequiresWebPartClientScript()
	{
		return false;
	}

	/// <param name="op"></param>
	/// <param name="controlId"></param>
	/// <param name="propertyName"></param>
	/// <param name="eventName"></param>
	/// <param name="keyField"></param>
	/// <param name="keyValue"></param>
	/// <param name="dataField"></param>
	public virtual void AddDataBinding(string op, string controlId, string propertyName, string eventName, string keyField, string keyValue, string dataField)
	{
	}

	internal void ResolveMondoCAMLParamValues(XsltArgumentList argList, BaseDdwRuntime runtime)
	{
		XsltListViewWebPart xsltListViewWebPart = this as XsltListViewWebPart;
		string listRootFolder = ListRootFolder;
		if (xsltListViewWebPart == null)
		{
			runtime.SetVar(runtime.Filter, string.Empty);
			runtime.SetVar(runtime.RootFolder, listRootFolder);
			runtime.SetVar(runtime.WPQ, "WPQ1");
			runtime.SetVar(runtime.FreeForm, "FALSE");
		}
		if (base.Web == null)
		{
			return;
		}
		if (base.Web.Site != null)
		{
			string text = base.Web.Site.ServerRelativeUrl;
			if (text == "/")
			{
				text = string.Empty;
			}
			string url = base.Web.Site.Url;
			int length = url.Length - text.Length;
			string urlToEncode = url.Substring(0, length);
			argList.AddParam("HttpHost", string.Empty, SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true));
			argList.AddParam("RootSiteUrl", string.Empty, SPHttpUtility.UrlPathEncode(url, allowHashParameter: true));
		}
		else
		{
			Uri uri = new Uri(base.Web.Url);
			string urlToEncode2 = uri.Scheme + "://" + uri.Host;
			argList.AddParam("HttpHost", string.Empty, SPHttpUtility.UrlPathEncode(urlToEncode2, allowHashParameter: true));
			argList.AddParam("RootSiteUrl", string.Empty, SPHttpUtility.UrlPathEncode("http://norootaccess", allowHashParameter: true));
		}
		if (IsMondoCAMLWebPart() && SPUtilityInternal.IsUserAuthenticated && base.Web.CurrentUser != null)
		{
			argList.AddParam("Userid", string.Empty, base.Web.CurrentUser.ID);
		}
		argList.AddParam("WebTitle", string.Empty, SPHttpUtility.EcmaScriptStringLiteralEncode(base.Web.Title));
		if (SPList != null)
		{
			argList.AddParam("ListTitle", string.Empty, SPHttpUtility.EcmaScriptStringLiteralEncode(SPList.Title));
		}
		argList.AddParam("Language", string.Empty, base.Web.Language);
		argList.AddParam("ImagesPath", string.Empty, ImagesPathForContextInfo);
		argList.AddParam("HttpPath", string.Empty, HttpPathForContextInfo);
		argList.AddParam("HttpVDir", string.Empty, HttpRootForContextInfo);
		argList.AddParam("HttpVDirUniEncoded", string.Empty, SPHttpUtility.UrlPathEncode(CurrentWeb.Url, allowHashParameter: true, encodeUnicodeCharacters: true));
		argList.AddParam("PageUrl", string.Empty, SPEncode.UrlEncodeAsUrl(base.Web.DefaultUrl));
		if (base.Qualifier != null)
		{
			argList.AddParam(runtime.WPQ, string.Empty, base.Qualifier);
		}
		if (!base.IsDesignTime)
		{
			if (_pagePath != null)
			{
				argList.AddParam("PagePath", string.Empty, SPEncode.UrlEncodeAsUrl(_pagePath));
			}
			else if (Page != null)
			{
				string text2;
				if (SPContext.Current != null && SPContext.Current.HasRemoteContext)
				{
					text2 = SPAlternateUrl.ContextUri.GetLeftPart(UriPartial.Path);
				}
				else
				{
					text2 = Page.Request.Path;
					if (text2.StartsWith("/_layouts/", StringComparison.OrdinalIgnoreCase))
					{
						text2 = SPUtility.ConcatUrls(base.Web.ServerRelativeUrl, text2);
					}
				}
				argList.AddParam("PagePath", string.Empty, SPEncode.UrlEncodeAsUrl(text2));
			}
			argList.AddParam("PresenceEnabled", string.Empty, base.Web.EffectivePresenceEnabled ? "1" : "0");
		}
		argList.AddParam("Project", string.Empty, listRootFolder);
		if (!string.IsNullOrEmpty(ViewTitleForContextInfo))
		{
			argList.AddParam("ViewTitle", string.Empty, SPHttpUtility.EcmaScriptStringLiteralEncode(ViewTitleForContextInfo));
		}
		if (!string.IsNullOrEmpty(ViewForContextInfo))
		{
			argList.AddParam("View", string.Empty, ViewForContextInfo);
		}
		if (SPList is SPDocumentLibrary && xsltListViewWebPart == null)
		{
			SPDocumentLibrary sPDocumentLibrary = (SPDocumentLibrary)SPList;
			argList.AddParam("ListProperty_TemplateUrl", string.Empty, base.Web.Url + "/" + sPDocumentLibrary.DocumentTemplateUrl);
		}
		if (SPList != null)
		{
			string text3 = base.Web.ServerRelativeUrl.TrimEnd('/');
			argList.AddParam("ListUrlDir", string.Empty, ListUrlDirForContextInfo);
			if (xsltListViewWebPart == null)
			{
				argList.AddParam("ListUrlDir_FALSE", string.Empty, text3 + "/" + listRootFolder);
				argList.AddParam("ListUrlDir_TRUE", string.Empty, listRootFolder);
			}
			else
			{
				argList.AddParam("ServerRelativeUrl", string.Empty, text3);
			}
			argList.AddParam("List", string.Empty, SPList.InternalName);
			if (xsltListViewWebPart != null)
			{
				argList.AddParam("FORM_DISPLAY", string.Empty, FormUrls.DisplayFormUrl);
				argList.AddParam("FORM_DISPLAY_HTMLURLATTRIBUTEENCODED", string.Empty, FormUrls.DisplayFormUrl_HtmlUrlAttributeEncoded);
				argList.AddParam("FORM_EDIT", string.Empty, FormUrls.EditFormUrl);
				argList.AddParam("FORM_NEW", string.Empty, FormUrls.NewFormUrl);
				argList.AddParam("ENCODED_FORM_NEW", string.Empty, FormUrls.NewFormUrl_Encoded);
			}
			else if (FormUrl != null)
			{
				argList.AddParam("URL_New", string.Empty, SPHttpUtility.UrlPathEncode(base.Web.Url + "/" + FormUrl["newform"], allowHashParameter: true));
				argList.AddParam("URL_NEW", string.Empty, SPHttpUtility.UrlPathEncode(base.Web.Url + "/" + FormUrl["newform"], allowHashParameter: true));
				argList.AddParam("URL_Edit", string.Empty, SPHttpUtility.UrlPathEncode(base.Web.Url + "/" + FormUrl["editform"], allowHashParameter: true));
				argList.AddParam("URL_EDIT", string.Empty, SPHttpUtility.UrlPathEncode(base.Web.Url + "/" + FormUrl["editform"], allowHashParameter: true));
				argList.AddParam("URL_Display", string.Empty, SPHttpUtility.UrlPathEncode(base.Web.Url + "/" + FormUrl["displayform"], allowHashParameter: true));
				argList.AddParam("URL_DISPLAY", string.Empty, SPHttpUtility.UrlPathEncode(base.Web.Url + "/" + FormUrl["displayform"], allowHashParameter: true));
			}
		}
		RegisterPageManager(argList);
	}

	internal void RegisterPageManager(XsltArgumentList argList)
	{
		if (_pageContentManager == null)
		{
			_pageContentManager = new PageContentManager(this);
		}
		if (argList != null)
		{
			argList.RemoveExtensionObject("urn:PageContentManager");
			argList.AddExtensionObject("urn:PageContentManager", _pageContentManager);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		base.Render(output);
		if (_pageContentManager != null)
		{
			_pageContentManager.Flush(ID);
		}
	}

	protected BaseXsltDataWebPart()
	{
	}
}
