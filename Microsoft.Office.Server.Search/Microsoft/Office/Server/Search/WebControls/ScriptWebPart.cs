using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:ScriptWebPart")]
public abstract class ScriptWebPart : Microsoft.SharePoint.WebPartPages.WebPart, IScriptControl
{
	public delegate void BeforeSerializeToClientEventHandler(object sender, BeforeSerializeToClientEventArgs e);

	public delegate void AfterSerializeToClientEventHandler(object sender, AfterSerializeToClientEventArgs e);

	private class SerializableCultureInfo
	{
		public string name;

		public NumberFormatInfo numberFormat;

		public DateTimeFormatInfo dateTimeFormat;

		public SerializableCultureInfo(CultureInfo cultureInfo)
		{
			name = cultureInfo.Name;
			numberFormat = cultureInfo.NumberFormat;
			dateTimeFormat = cultureInfo.DateTimeFormat;
		}
	}

	public class BeforeSerializeToClientEventArgs : EventArgs
	{
		private ScriptWebPart scriptWebPart;

		public ScriptWebPart ScriptWebPart => scriptWebPart;

		public BeforeSerializeToClientEventArgs(ScriptWebPart scriptWebPart)
		{
			this.scriptWebPart = scriptWebPart;
		}
	}

	public class AfterSerializeToClientEventArgs : EventArgs
	{
		private ScriptWebPart scriptWebPart;

		public ScriptWebPart ScriptWebPart => scriptWebPart;

		public AfterSerializeToClientEventArgs(ScriptWebPart scriptWebPart)
		{
			this.scriptWebPart = scriptWebPart;
		}
	}

	private const string CacheKey = "ScriptWebPart";

	private const string SiteCollectionPlaceHolder = "~sitecollection";

	private static readonly Guid SearchWebpartsFeatureId = new Guid("EAF6A128-0482-4F71-9A2F-B1C650680E77");

	private JavaScriptSerializer scriptSerializer;

	private bool emitStyleReference = true;

	private string renderTemplateId = "";

	private Dictionary<string, object> states;

	private List<ControlMessage> messages;

	private bool showDataErrors;

	private string alternateErrorMessage;

	private ScriptManager scriptManager;

	private List<ServerIncludeScript> serverIncludeScripts;

	internal bool RenderOnServer;

	protected JavaScriptSerializer ScriptSerializer
	{
		get
		{
			if (scriptSerializer == null)
			{
				scriptSerializer = new JavaScriptSerializer();
			}
			return scriptSerializer;
		}
	}

	protected virtual string ClientControlType
	{
		get
		{
			ScriptDescriptorComponentTypeAttribute scriptDescriptorComponentTypeAttribute = TypeDescriptor.GetAttributes(this)[typeof(ScriptDescriptorComponentTypeAttribute)] as ScriptDescriptorComponentTypeAttribute;
			return scriptDescriptorComponentTypeAttribute.ComponentType;
		}
	}

	internal bool SkipUserPreferenceFetching { get; set; }

	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool EmitStyleReference
	{
		get
		{
			return emitStyleReference;
		}
		set
		{
			emitStyleReference = value;
		}
	}

	[ClientPropertyName("renderTemplateId")]
	[DefaultValue("")]
	[ExtenderControlProperty]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string RenderTemplateId
	{
		get
		{
			return renderTemplateId;
		}
		set
		{
			value = RevertSiteCollectionToken(value);
			if (IsTemplateLocationValid(value))
			{
				renderTemplateId = value;
			}
		}
	}

	[ClientPropertyName("delayLoadTemplateScripts")]
	[ExtenderControlProperty]
	public virtual bool DelayLoadTemplateScripts => true;

	[ClientPropertyName("states")]
	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ExtenderControlProperty]
	[WebBrowsable(false)]
	[WebPartStorage(Storage.None)]
	public Dictionary<string, object> States
	{
		get
		{
			if (states == null)
			{
				states = new Dictionary<string, object>();
			}
			return states;
		}
		set
		{
			states = value;
		}
	}

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string StatesJson
	{
		get
		{
			return ScriptSerializer.Serialize(States);
		}
		set
		{
			States = ScriptDeserialize<Dictionary<string, object>>(value);
		}
	}

	[ClientPropertyName("messages")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	public List<ControlMessage> Messages
	{
		get
		{
			if (messages == null)
			{
				messages = new List<ControlMessage>();
			}
			return messages;
		}
	}

	[ClientPropertyName("showDataErrors")]
	[DefaultValue(false)]
	[ExtenderControlProperty]
	public bool ShowDataErrors
	{
		get
		{
			return showDataErrors;
		}
		set
		{
			showDataErrors = value;
		}
	}

	[ClientPropertyName("alternateErrorMessage")]
	[DefaultValue(null)]
	[ExtenderControlProperty]
	[Multilingual]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(true)]
	public string AlternateErrorMessage
	{
		get
		{
			return alternateErrorMessage;
		}
		set
		{
			alternateErrorMessage = value;
		}
	}

	protected ScriptApplicationManager AppManager => ScriptApplicationManager.GetCurrent(Page);

	protected bool IsPageInEditMode
	{
		get
		{
			if (base.WebPartManager != null)
			{
				return base.WebPartManager.DisplayMode != WebPartManager.BrowseDisplayMode;
			}
			return false;
		}
	}

	protected string CsrContainerId => ClientID + "_csr";

	private ScriptManager ScriptManager
	{
		get
		{
			if (scriptManager == null)
			{
				scriptManager = ScriptManager.GetCurrent(Page);
			}
			return scriptManager;
		}
	}

	[DefaultValue(null)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public List<ServerIncludeScript> ServerIncludeScripts
	{
		get
		{
			return serverIncludeScripts;
		}
		set
		{
			if (value != null)
			{
				foreach (ServerIncludeScript item in value)
				{
					if (item != null)
					{
						string text = RevertSiteCollectionToken(item.path);
						if (!IsTemplateLocationValid(text))
						{
							text = string.Empty;
						}
						item.path = text;
					}
				}
			}
			serverIncludeScripts = value;
		}
	}

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string ServerIncludeScriptsJson
	{
		get
		{
			return ScriptSerializer.Serialize(ServerIncludeScripts);
		}
		set
		{
			ServerIncludeScripts = ScriptDeserialize<List<ServerIncludeScript>>(value);
		}
	}

	public event BeforeSerializeToClientEventHandler BeforeSerializeToClient;

	public event AfterSerializeToClientEventHandler AfterSerializeToClient;

	public override string LoadResource(string strId)
	{
		string stringByStringId = Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId(strId);
		if (stringByStringId != null)
		{
			return stringByStringId;
		}
		return base.LoadResource(strId);
	}

	protected override void OnInit(EventArgs e)
	{
		if (AppManager != null)
		{
			AppManager.RegisterScriptWebPart(this);
		}
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		using (new SPMonitoredScope("ScriptWebPart.OnLoad", TraceSeverity.Medium))
		{
			bool flag = PublishingHttpModule.IsContextPageForOutputCache() && !Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous;
			if (IsWebCrawler() || RenderOnServer || (Page != null && Page.Request != null && Page.Request.QueryString["RenderOnServer"] != null && Page.Request.QueryString["RenderOnServer"] == "true" && !flag))
			{
				ULS.SendTraceTag(2409414u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "ScriptWebPart with id of '{0}' is in server rendering mode.", ClientID);
				RenderOnServer = true;
			}
			if (!RenderOnServer)
			{
				RegisterFrameworkScript();
			}
			if (EmitStyleReference)
			{
				CssRegistration.Register("Themable/searchv15.css");
			}
		}
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (!RenderOnServer)
		{
			if (ScriptManager != null)
			{
				ScriptManager.RegisterScriptControl(this);
			}
			ScriptLink.EnableScriptGlobalization = true;
			RegisterTemplateScript(RenderTemplateId);
			if (ServerIncludeScripts != null)
			{
				foreach (ServerIncludeScript serverIncludeScript in ServerIncludeScripts)
				{
					serverIncludeScript?.Register(Page);
				}
			}
		}
		base.OnPreRender(e);
		OnBeforeSerializeToClient(new BeforeSerializeToClientEventArgs(this));
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		if (!RenderOnServer)
		{
			if (ScriptManager != null)
			{
				ScriptManager.RegisterScriptDescriptors(this);
			}
			output.Write("<div componentid=\"{0}\" id=\"{0}\"></div>", CsrContainerId);
		}
		AddNoScriptWarningMessage(output);
		base.RenderWebPart(output);
	}

	public override string[] GetThemedImages()
	{
		return new string[2] { "searchresultui.png", "ecbarw.png" };
	}

	protected virtual bool IsTemplateLocationValid(string templateLink)
	{
		return true;
	}

	public virtual IEnumerable<ScriptReference> GetScriptReferences()
	{
		return null;
	}

	public virtual IEnumerable<ScriptDescriptor> GetScriptDescriptors()
	{
		ScriptBehaviorDescriptor scriptBehaviorDescriptor = new ScriptBehaviorDescriptor(ClientControlType, CsrContainerId);
		ScriptObjectBuilder.DescribeSimpleComponent(this, scriptBehaviorDescriptor);
		OnAfterSerializeToClient(new AfterSerializeToClientEventArgs(this));
		return new ScriptDescriptor[1] { scriptBehaviorDescriptor };
	}

	protected virtual void OnAfterSerializeToClient(AfterSerializeToClientEventArgs e)
	{
		using (new SPMonitoredScope("ScriptWebPart.OnAfterSerializeToClient"))
		{
			if (this.AfterSerializeToClient != null)
			{
				this.AfterSerializeToClient(this, e);
			}
		}
	}

	protected virtual void OnBeforeSerializeToClient(BeforeSerializeToClientEventArgs e)
	{
		using (new SPMonitoredScope("ScriptWebPart.OnBeforeSerializeToClient"))
		{
			if (this.BeforeSerializeToClient != null)
			{
				this.BeforeSerializeToClient(this, e);
			}
		}
	}

	protected virtual void AddNoScriptWarningMessage(HtmlTextWriter output)
	{
		string arg = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ScriptWebPart_ErrorMessage_NoJavascript));
		output.Write("<noscript><div id=\"{0}\">{1}</div></noscript>", ClientID + "_noscript", arg);
	}

	protected virtual void ShowMissingFeatureMessageIfNeeded()
	{
		if (SPContext.Current != null && SPContext.Current.Site != null && SPContext.Current.Site.Features[SearchWebpartsFeatureId] == null)
		{
			ULS.SendTraceTag(1669318u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Search 'Web Parts and Support Files' feature '{0}' is no activated.", SearchWebpartsFeatureId);
			Messages.Add(new ControlMessage(null, MessageLevel.Error, -1, null, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.ScriptWebPart_ErrorMessage_SearchFeatureNotActivated), "", "", ULS.CorrelationGetVisibleID().ToString(), showInEditModeOnly: false, showForViewerUsers: true, encodeDetails: true));
		}
	}

	protected static IEnumerable<T> Union<T>(IEnumerable<IEnumerable<T>> all, IEqualityComparer<T> comparer)
	{
		IEnumerable<T> enumerable = Enumerable.Empty<T>();
		if (all != null)
		{
			foreach (IEnumerable<T> item in all)
			{
				if (item != null)
				{
					enumerable = ((comparer != null) ? enumerable.Union(item) : enumerable.Union(item, comparer));
				}
			}
		}
		return enumerable;
	}

	protected virtual void RegisterTemplateScript(string path)
	{
		if (DelayLoadTemplateScripts || string.IsNullOrEmpty(path))
		{
			return;
		}
		string[] array = path.Split('?');
		if (array != null && array.Length > 0)
		{
			path = array[0];
		}
		if (!string.IsNullOrEmpty(path) && path.EndsWith(".js", StringComparison.OrdinalIgnoreCase))
		{
			string ctag = null;
			if (path.StartsWith("~", StringComparison.OrdinalIgnoreCase) && SPContext.Current != null && SPContext.Current.Web != null)
			{
				ctag = SPContext.Current.Web.SiteClientTag.ToString(CultureInfo.InvariantCulture);
			}
			ScriptLink.RegisterScriptAfterUI(Page, path, localizable: false, null, ctag);
		}
	}

	internal string RevertSiteCollectionToken(string path)
	{
		if (!string.IsNullOrEmpty(path) && SPUrlUtility.IsUrlRelative(path) && SPContext.Current != null && SPContext.Current.Site != null && path.StartsWith(SPContext.Current.Site.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
		{
			path = string.Format(CultureInfo.InvariantCulture, "{0}{1}{2}", new object[3]
			{
				"~sitecollection",
				SPContext.Current.Site.ServerRelativeUrl.Equals("/", StringComparison.OrdinalIgnoreCase) ? "/" : string.Empty,
				path.Remove(0, SPContext.Current.Site.ServerRelativeUrl.Length)
			});
		}
		return path;
	}

	internal void UpdateWebPartProperty()
	{
		if (SPContext.Current == null || SPContext.Current.Site == null)
		{
			return;
		}
		Guid siteId = SPContext.Current.Site.ID;
		Guid webId = SPContext.Current.Web.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteId);
			using SPWeb sPWeb = sPSite.OpenWeb(webId);
			if (sPWeb != null)
			{
				sPWeb.AllowUnsafeUpdates = true;
				if (base.WebPartManager != null)
				{
					((SPWebPartManager)base.WebPartManager).SaveChanges(base.StorageKey);
				}
				sPWeb.Update();
			}
		});
	}

	protected virtual void RegisterFrameworkScript()
	{
		ScriptLink.RegisterScriptAfterUI(Page, "Search.ClientControls.js", localizable: false);
	}

	private bool IsWebCrawler()
	{
		if (Page != null && Page.Request != null)
		{
			return Page.Request.Browser.Crawler;
		}
		return false;
	}

	protected T ScriptDeserialize<T>(string propertyJson)
	{
		try
		{
			return ScriptSerializer.Deserialize<T>(propertyJson);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1417988u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Deserializing JSON string {0} failed: {1}", propertyJson, ex);
			Messages.Add(new ControlMessage(null, MessageLevel.Error, -1, ex.GetType().ToString(), ex.Message, "", ex.StackTrace, ULS.CorrelationGetVisibleID().ToString(), showInEditModeOnly: false, showForViewerUsers: true, encodeDetails: true));
			throw ex;
		}
	}

	protected bool IsSharePointCrawler()
	{
		if (!base.DesignMode && Page != null && Page.Request != null)
		{
			return SPUtility.IsSearchRequest(Page.Request);
		}
		return false;
	}
}
