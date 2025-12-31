using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Specifies the user interface (UI) control that displays the results for a search query to a federated location. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ComVisible(false)]
[Designer(typeof(SPControlDesigner))]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:FederatedResultsWebPart")]
public class FederatedResultsWebPart : SearchResultsBaseWebPart, IDesignerEventAccessor
{
	private const string SummaryIDPrefix = "Summary_";

	private const string SummaryDivPrefix = "Summary_Div_";

	private string _Location;

	private bool _LoadAsync = true;

	private bool _ShowLoadingImage = true;

	private string _LoadingImageUrl = "/_layouts/images/gears_an.gif";

	private string _LoadingImageToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SummaryResults_LoadingSummaryResults_Link);

	private bool _IsCallback;

	private string _WebpartEncompassingDivId = string.Empty;

	private string _WebpartQualifierId = string.Empty;

	internal QueryManager _Qdra;

	/// <summary>Gets or sets the location for the Federated Results Web Part.</summary>
	/// <returns>The string representing the display name for a federated location.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string Location
	{
		get
		{
			return _Location;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				_Location = string.Empty;
			}
			else
			{
				_Location = value;
			}
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the Federated Results Web Part loads asynchronously or synchronously.</summary>
	/// <returns>true if the Web Part loads asynchronously; otherwise false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool LoadAsynchronously
	{
		get
		{
			return _LoadAsync;
		}
		set
		{
			_LoadAsync = value;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the Federated Results Web Part should display an image while waiting for search results to be returned and displayed. </summary>
	/// <returns>true if an image should be displayed; otherwise, false.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShowLoadingImage
	{
		get
		{
			return _ShowLoadingImage;
		}
		set
		{
			_ShowLoadingImage = value;
		}
	}

	/// <summary>Gets or sets the image URL for the Web Part’s Loading Image.</summary>
	/// <returns>The string representing the Loading Image URL.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string LoadingImageUrl
	{
		get
		{
			return _LoadingImageUrl;
		}
		set
		{
			_LoadingImageUrl = value;
		}
	}

	/// <summary>Gets or sets the tool tip displayed for the Web Part’s Loading Image. </summary>
	/// <returns>The string representing the text to display for the tool tip.</returns>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string LoadingImageToolTip
	{
		get
		{
			return _LoadingImageToolTip;
		}
		set
		{
			_LoadingImageToolTip = value;
		}
	}

	/// <summary>Gets the tool part for the FederatedResultsWebpart.</summary>
	protected override ToolPart ToolPart => new SummaryResultsToolPart();

	/// <summary>Gets or sets a Boolean value specifying whether the Federated Results Web Part should retrieve search results.</summary>
	/// <returns>true if results should be retrieved; otherwise, false.</returns>
	protected bool ShouldGetResults
	{
		get
		{
			if (!base.IsLocationTriggered)
			{
				return false;
			}
			if (!LoadAsynchronously || (LoadAsynchronously && _IsCallback))
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.FederatedResultsWebPart" /> class. </summary>
	public FederatedResultsWebPart()
	{
		base.CharactersInUrl = 25;
		base.ResultsPerPage = 3;
		base.ShowMoreLink = true;
	}

	/// <summary>Creates the System.Xml.XPath.XPathNavigation object containing the results data from the federated search location.</summary>
	/// <param name="viewPath">The path of the view to retrieve.</param>
	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		try
		{
			EnsureWebpartReady();
			if (!ShouldGetResults)
			{
				return null;
			}
			FederatedResultsDatasource federatedResultsDatasource = DataSource as FederatedResultsDatasource;
			XPathNavigator xPathNavigator = federatedResultsDatasource.GetView().GetXPathNavigator(null);
			if (xPathNavigator != null)
			{
				RecordDataXmlAsInfo(xPathNavigator);
			}
			base.ShouldRender = true;
			return xPathNavigator;
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
			if (ex.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
		}
		return null;
	}

	/// <summary>Creates the data source control for the Federated Results Web Part.</summary>
	protected override void CreateDataSource()
	{
		DataSource = new FederatedResultsDatasource(this);
	}

	/// <summary>Configures the Federated Results Web Part’s connection to the federated location.</summary>
	protected override void ConfigureDataSourceProperties()
	{
		base.ConfigureDataSourceProperties();
		if (!(DataSource is FederatedResultsDatasource federatedResultsDatasource))
		{
			throw new WebPartPageUserException(_DataSourceIsNullError);
		}
		federatedResultsDatasource.Location = Location;
	}

	/// <summary>Sets the XSLT transformation used to display the search results, properties retrieved, and sample data for the Federated Results Web Part.</summary>
	protected override void SetVisualization()
	{
		if (!base.UseLocationVisualization)
		{
			return;
		}
		if (SearchContext.Current == null)
		{
			ULS.SendTraceTag(1684944238u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "FederatedResultsWebPart: SearchContext.Current is null. Not setting visualisation");
		}
		else
		{
			if (string.IsNullOrEmpty(Location))
			{
				return;
			}
			LocationConfigurationCollection locationConfigurations = Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache((SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current), forceRefresh: false).LocationConfigurations;
			LocationConfiguration configuration = null;
			locationConfigurations.TryGetLocationConfigurationByInternalName(Location, out configuration);
			if (configuration == null)
			{
				ULS.SendTraceTag(1684944239u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "FederatedResultsWebPart: Couldnt find location with internal name {0}", Location);
				return;
			}
			try
			{
				configuration?.ThrowIfRestrictedAccess();
			}
			catch (UnauthorizedAccessException)
			{
				ULS.SendTraceTag(1684944240u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "FederatedResultsWebPart: Site restriction exists on location with internal name {0}", Location);
				return;
			}
			if (configuration.SummaryVisualization == null)
			{
				ULS.SendTraceTag(1684944241u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "FederatedResultsWebPart: Couldnt find summary visualisation for location: {0}", Location);
				return;
			}
			if (!string.Equals(Xsl, configuration.SummaryVisualization.Xsl, StringComparison.Ordinal))
			{
				Xsl = configuration.SummaryVisualization.Xsl;
			}
			base.PropertiesToRetrieve = configuration.SummaryVisualization.Properties;
			base.SampleData = configuration.SummaryVisualization.SampleData;
		}
	}

	/// <summary>Raises an event when the control designer loads.</summary>
	/// <param name="e">An object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerLoad(EventArgs e)
	{
		_IsInDesigner = true;
		OnLoad(e);
	}

	/// <summary>Raises an event after the control designer is loaded but prior to rendering.</summary>
	/// <param name="e">An object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerPreRender(EventArgs e)
	{
		OnPreRender(e);
	}

	protected override void OnInit(EventArgs e)
	{
		string name = Title + " OnInit";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				_Qdra = SharedQueryManager.GetInstance(Page).QueryManager;
				base.OnInit(e);
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
			}
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "FederatedResults::OnInit", DateTime.Now - now);
			}
		}
	}

	/// <summary>Raises the OnLoad event for the Federated Results Web Part.</summary>
	/// <param name="e">An object that contains the event data.</param>
	protected override void OnLoad(EventArgs e)
	{
		string name = Title + " OnLoad";
		using (new SPMonitoredScope(name))
		{
			try
			{
				_WebpartEncompassingDivId = "Summary_Div_" + base.WebpartId;
				_WebpartQualifierId = "Summary_" + base.WebpartId;
				base.OnLoad(e);
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
			}
		}
	}

	protected override void CreateChildControls()
	{
		string name = Title + " CreateChildControls";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			base.CreateChildControls();
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "FederatedResults::CreateChildControls", DateTime.Now - now);
			}
		}
	}

	/// <summary>Returns the string that results from the RaiseCallbackEvent method.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string GetCallbackResult()
	{
		string text = base.GetCallbackResult();
		if (string.IsNullOrEmpty(text))
		{
			text = InvokeCallbackEvent(eventArgument);
		}
		return text;
	}

	/// <summary>Raises the PreRender event that occurs immediately before the Federated Results Web Part is rendered to its containing Web Part Page.</summary>
	/// <param name="e">An object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		string name = Title + " OnPreRender";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				EnsureWebpartReady();
				if (!base.IsLocationTriggered)
				{
					return;
				}
				if (LoadAsynchronously)
				{
					base.IsWireSRBLinksSuppressed = true;
					if (base.IsQueryLoggingEnabled)
					{
						SetQueryInfoValues();
					}
					if (!_IsCallback)
					{
						Page.ClientScript.RegisterStartupScript(Page.GetType(), _WebpartQualifierId + "_SummaryClientCallBack", GetScriptForCallBack(), addScriptTags: true);
						Page.ClientScript.RegisterStartupScript(Page.GetType(), "OnError", GetScriptForOnError(), addScriptTags: true);
					}
				}
				if (LoadAsynchronously && _IsCallback)
				{
					base.IsQueryLoggingInitSuppressed = true;
				}
				base.OnPreRender(e);
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
			}
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "FederatedResults::OnPreRender", DateTime.Now - now);
			}
		}
	}

	/// <summary>Renders the HTML for the Federated Results Web Part.</summary>
	/// <param name="output">An object that renders the content of the Federated Results Web Part. </param>
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		string name = Title + " RenderWebPart";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				EnsureWebpartReady();
				if (!base.ShouldRender)
				{
					return;
				}
				if (LoadAsynchronously && !_IsCallback)
				{
					LiteralControl literalControl = new LiteralControl("<div id=\"" + _WebpartEncompassingDivId + "\" aria-live=\"polite\" style=\"padding-top:5px;\">");
					literalControl.RenderControl(output);
					if (ShowLoadingImage)
					{
						string text = "<center><img src='" + SPHttpUtility.HtmlUrlAttributeEncode(LoadingImageUrl) + "' alt='" + HttpEncodingUtility.HtmlAttributeEncode(LoadingImageToolTip) + "' style='border-width:0px; height: 15px; width: 15px;' /></center>";
						LiteralControl literalControl2 = new LiteralControl(text);
						literalControl2.RenderControl(output);
					}
					LiteralControl literalControl3 = new LiteralControl("</div>");
					literalControl3.RenderControl(output);
				}
				else
				{
					base.RenderWebPart(output);
				}
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, base.ShowMessages));
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, base.ShowMessages));
			}
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "FederatedResults::Render", DateTime.Now - now);
			}
		}
	}

	/// <summary>Sets the values for the <see cref="T:Microsoft.Office.Server.Search.Query.QueryInfo" /> object if query logging is enabled.</summary>
	protected override void SetQueryInfoValues()
	{
		base.SetQueryInfoValues();
		if (!(DataSource is FederatedResultsDatasource federatedResultsDatasource))
		{
			ULS.SendTraceTag(1684944242u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Data source is null. Setting ShouldLogQuery to false");
			base.ShouldLogQuery = false;
			return;
		}
		if (string.IsNullOrEmpty(federatedResultsDatasource.Location))
		{
			ULS.SendTraceTag(1684944243u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "Location is null or empty. Setting ShouldLogQuery to false");
			base.ShouldLogQuery = false;
		}
		base.QueryInfo.Location = federatedResultsDatasource.Location;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="eventArgument"></param>
	protected string InvokeCallbackEvent(string eventArgument)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter writer = new HtmlTextWriter(stringWriter);
		_IsCallback = true;
		Microsoft.Office.Server.Search.WebControls.SearchStatsControl searchStatsControl = new Microsoft.Office.Server.Search.WebControls.SearchStatsControl(_Qdra, DateTime.Now);
		searchStatsControl.RenderInUI = false;
		EnsureChildControls();
		Page.Controls.AddAt(Page.Controls.Count, searchStatsControl);
		OnPreRender(null);
		RenderControl(writer);
		string text = string.Empty;
		StringBuilder stringBuilder = new StringBuilder(string.Empty);
		if (base.QueryInfo != null)
		{
			stringBuilder = base.QueryInfo.GetEncodedQueryInfoSoapEnvelop(Page);
			text = "<input type=\"hidden\" id=\"" + HttpEncodingUtility.HtmlAttributeEncode(QueryInfo.QueryLoggingEnvHiddenFieldNameUpdated(base.WebpartId)) + "\" value=\"" + HttpEncodingUtility.HtmlAttributeEncode(stringBuilder.ToString()) + "\" />";
		}
		searchStatsControl.LogTimingsToETW();
		return stringWriter.ToString() + text;
	}

	private string GetScriptForCallBack()
	{
		string callbackEventReference = Page.ClientScript.GetCallbackEventReference(this, "arg", _WebpartQualifierId + "_SummaryClientCallBack", "context", "OnError", useAsync: true);
		string value = _WebpartQualifierId + "_PrepareForQueryLogging";
		StringBuilder stringBuilder = new StringBuilder();
		string text = "IsPost=TRUE";
		stringBuilder.Append("var aspnetForm = document.forms[0];");
		stringBuilder.Append("var formAction = (aspnetForm == null)? null : aspnetForm.action;");
		stringBuilder.Append("if (formAction != null && formAction.indexOf('?') > -1 && formAction.indexOf('" + text + "') == -1) {");
		stringBuilder.Append("aspnetForm.action += '&" + text + "'");
		stringBuilder.Append("}");
		stringBuilder.Append("function ");
		stringBuilder.Append(_WebpartQualifierId);
		stringBuilder.Append("_pageReady()\r\n                        {\r\n                             var arg=''; \r\n                             var context='';\r\n                             if(document.getElementById('");
		stringBuilder.Append(_WebpartEncompassingDivId);
		stringBuilder.Append("') != null)\r\n                             {\r\n                                 ");
		stringBuilder.Append(callbackEventReference);
		stringBuilder.Append(";\r\n                             }\r\n                        }\r\n                        function ");
		stringBuilder.Append(_WebpartQualifierId);
		stringBuilder.Append("_SummaryClientCallBack(htmlToRender, context) \r\n                        {\r\n                            var displayDiv = document.getElementById('");
		stringBuilder.Append(_WebpartEncompassingDivId);
		stringBuilder.Append("');\r\n                            if(displayDiv != null)\r\n                            {\r\n                                displayDiv.innerHTML=htmlToRender;\r\n                            }\r\n                            if (typeof(");
		stringBuilder.Append(value);
		stringBuilder.Append(") != 'undefined')\r\n                           {\r\n                               ");
		stringBuilder.Append(value);
		stringBuilder.Append("();\r\n                           }\r\n                        }\r\n                        ");
		if (base.QueryInfo != null)
		{
			stringBuilder.Append("\r\n                        function ");
			stringBuilder.Append(value);
			stringBuilder.Append("()\r\n                        {\r\n                            var envId = '");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(QueryInfo.QueryLoggingEnvHiddenFieldName(base.WebpartId)));
			stringBuilder.Append("';\r\n                            var updatedQLogEnv = document.getElementById('");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(QueryInfo.QueryLoggingEnvHiddenFieldNameUpdated(base.WebpartId)));
			stringBuilder.Append("');\r\n                            if (updatedQLogEnv && updatedQLogEnv.value)\r\n                            {\r\n                                envId = '");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(QueryInfo.QueryLoggingEnvHiddenFieldNameUpdated(base.WebpartId)));
			stringBuilder.Append("';\r\n                            }\r\n                            ");
			stringBuilder.Append(base.QueryInfo.GetWireSRBLinksCall(Page, "1", base.WebpartId));
			stringBuilder.Append("\r\n                        } \r\n                        ");
		}
		stringBuilder.Append(_WebpartQualifierId + "_pageReady();");
		return stringBuilder.ToString();
	}

	private static string GetScriptForOnError()
	{
		return "\r\n                function OnError(message, context) \r\n                {\r\n                    alert(message);\r\n                }";
	}
}
