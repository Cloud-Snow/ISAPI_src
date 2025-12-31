using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Cache;
using System.Net.Security;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using System.Web;
using System.Web.Script.Serialization;
using System.Web.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ClientCallableType(Name = "ModuleLink", ServerTypeId = "{6585CBBD-FB91-45E7-B687-08D8CD8FF94C}", IsBeta = true)]
[NonVisualControl]
[ParseChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ModuleLink : SPControl
{
	internal sealed class ResourceManifest
	{
		public ClientResources Resources { get; set; }

		public string[] Cdns { get; set; }

		public string Key { get; set; }
	}

	internal sealed class ClientResources
	{
		private SortedSet<string> sortedCultures;

		public IEnumerable<ScriptResource> Scripts { get; set; }

		public IDictionary<string, string[]> Bundles { get; set; }

		public object Shim { get; set; }

		public IDictionary<string, string[]> Scenarios { get; set; }

		public string[] Cultures { get; set; }

		public bool HasCulture(string culture)
		{
			if (Cultures == null)
			{
				return false;
			}
			lock (Cultures)
			{
				if (sortedCultures == null)
				{
					sortedCultures = new SortedSet<string>();
					int i = 0;
					for (int num = Cultures.Length; i < num; i++)
					{
						sortedCultures.Add(Cultures[i]);
					}
				}
				return sortedCultures.Contains(culture);
			}
		}
	}

	internal sealed class ScriptResource
	{
		public string Name { get; set; }

		public string Path { get; set; }

		public bool Localized { get; set; }
	}

	private const string ManifestsRelativePath = "template\\manifests";

	private const string RequireJsConfigScriptBlockKey = "RequireJsConfig";

	private const string RequireJsConfigScriptBlockFormat = "require.config({{paths:{0},bundles:{1},shim:{2},deps:{3},baseUrl:\"{4}\",waitSeconds:0,enforceDefine:true}});";

	private const string MarketQueryStringKey = "market";

	private static readonly SPVolatileCache<string, ResourceManifest> resourceManifestCache = new SPVolatileCache<string, ResourceManifest>("Resource Manifest Cache");

	private string requireJsConfigScriptBlock = string.Empty;

	public string ManifestName { get; set; }

	public string ScenarioName { get; set; }

	private bool BypassManifestCache
	{
		get
		{
			bool flag = false;
			if (!flag)
			{
				flag = UsingRedirectCookie;
			}
			return flag;
		}
	}

	internal static bool UsingRedirectCookie => RedirectCookieUri != null;

	private static Uri RedirectCookieUri
	{
		get
		{
			Uri result = null;
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DebugOnlyCookieRedirect))
			{
				HttpRequest request = SPContext.Current.HttpRequestContext.Request;
				HttpCookie httpCookie = request.Cookies["srr"];
				if (httpCookie != null)
				{
					string uriString = (httpCookie.Value.StartsWith("http", StringComparison.OrdinalIgnoreCase) ? httpCookie.Value : (SPAlternateUrl.ContextUri.Scheme + "://" + httpCookie.Value));
					if (Uri.TryCreate(uriString, UriKind.Absolute, out result))
					{
						result = SPAlternateUrl.FixupScheme(result, request);
					}
				}
			}
			return result;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Page != null)
		{
			ULS.SendTraceTag(7341642u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ModuleLink is attempting to load the resource manifest named '{0}' on the page '{1}'", ManifestName, base.PageUri);
			bool isLocalManifest;
			ResourceManifest resourceManifest = GetResourceManifest(ManifestName, out isLocalManifest, BypassManifestCache);
			requireJsConfigScriptBlock = GetRequireJsScriptBlock(resourceManifest, isLocalManifest, out var _, ScenarioName);
			if (Page.Form != null)
			{
				ULS.SendTraceTag(6890688u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ModuleLink is rendering on '{0}' using the ASP.NET ScriptManager", base.PageUri);
				ScriptLink.Register(Page, "require.js", localizable: false);
				SPPageContentManager.RegisterStartupScript(this, typeof(ModuleLink), "RequireJsConfig" + ClientID, requireJsConfigScriptBlock);
			}
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		if (Page.Form == null)
		{
			ULS.SendTraceTag(6890689u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ModuleLink is rendering inline on the '{0}' page because no ASP.NET Form is available.", base.PageUri);
			writer.AddAttribute("type", "text/javascript");
			writer.AddAttribute("src", ScriptLink.GetScriptUrl(Page, "require.js", localizable: false));
			writer.RenderBeginTag("script");
			writer.RenderEndTag();
			writer.AddAttribute("type", "text/javascript");
			writer.RenderBeginTag("script");
			writer.Write(requireJsConfigScriptBlock);
			writer.RenderEndTag();
		}
	}

	[ClientCallableMethod(RESTfulExtensionMethod = true, OperationType = OperationType.Read)]
	internal static ResourceManifestInformation GetResourceManifestInformation(SPWeb web, string manifestName)
	{
		bool isLocalManifest;
		ResourceManifest resourceManifest = GetResourceManifest(manifestName, out isLocalManifest, UsingRedirectCookie);
		return GetResourceManifestInformation(resourceManifest, isLocalManifest);
	}

	internal static ResourceManifestInformation GetResourceManifestInformation(ResourceManifest resourceManifest, bool isLocalManifest, string scenarioName = null)
	{
		ResourceManifestInformation resourceManifestInformation = null;
		if (resourceManifest != null)
		{
			resourceManifestInformation = new ResourceManifestInformation();
			resourceManifestInformation.RequireJsScriptBlock = GetRequireJsScriptBlock(resourceManifest, isLocalManifest, out var baseUrl);
			resourceManifestInformation.BaseUrl = baseUrl;
			if (resourceManifest.Resources != null && resourceManifest.Resources.Scenarios != null)
			{
				resourceManifestInformation.ScenarioMapping = new Dictionary<string, string>();
				foreach (KeyValuePair<string, string[]> scenario in resourceManifest.Resources.Scenarios)
				{
					string value = string.Join(",", scenario.Value);
					resourceManifestInformation.ScenarioMapping.Add(scenario.Key, value);
				}
			}
		}
		return resourceManifestInformation;
	}

	internal static IDictionary<string, string> GetScriptPathData(ResourceManifest manifest, bool isLocalManifest)
	{
		IDictionary<string, string> dictionary = null;
		string culture = GetCulture(manifest, isLocalManifest);
		if (manifest != null && manifest.Resources != null)
		{
			dictionary = new Dictionary<string, string>();
			foreach (ScriptResource script in manifest.Resources.Scripts)
			{
				string text = script.Path.ToLowerInvariant();
				if (script.Localized && !string.IsNullOrEmpty(culture))
				{
					text = culture + "/" + text;
				}
				string text2 = GetScriptUrl(manifest, text);
				if (text2.EndsWith(".js", StringComparison.OrdinalIgnoreCase))
				{
					text2 = text2.Substring(0, text2.Length - 3);
				}
				dictionary.Add(script.Name, text2);
			}
		}
		return dictionary;
	}

	private static string GetRequireJsScriptBlock(ResourceManifest manifest, bool isLocalManifest, out string baseUrl, string scenarioName = null)
	{
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		IDictionary<string, string> obj = null;
		IDictionary<string, string[]> obj2 = null;
		object obj3 = null;
		string[] obj4 = null;
		baseUrl = "";
		if (manifest != null && manifest.Resources != null)
		{
			obj = GetScriptPathData(manifest, isLocalManifest);
			obj2 = manifest.Resources.Bundles;
			obj3 = manifest.Resources.Shim;
			if (!string.IsNullOrEmpty(scenarioName))
			{
				if (manifest.Resources.Scenarios.ContainsKey(scenarioName))
				{
					ULS.SendTraceTag(6890690u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ModuleLink is loading script dependencies on for scenario '{0}'.", scenarioName);
					obj4 = manifest.Resources.Scenarios[scenarioName];
				}
				else
				{
					ULS.SendTraceTag(6890691u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Unexpected, "The scenario with the name '{0}' was not found.", scenarioName);
				}
			}
			if (manifest.Cdns != null)
			{
				Uri baseUri = new Uri(manifest.Cdns[0]);
				Uri uri = new Uri(baseUri, manifest.Key + "/");
				baseUrl = uri.ToString();
			}
			else if (UsingRedirectCookie)
			{
				baseUrl = RedirectCookieUri.ToString();
			}
		}
		string text = javaScriptSerializer.Serialize(obj);
		string text2 = javaScriptSerializer.Serialize(obj2);
		string text3 = javaScriptSerializer.Serialize(obj3);
		string text4 = javaScriptSerializer.Serialize(obj4);
		string text5 = string.Format(CultureInfo.InvariantCulture, "require.config({{paths:{0},bundles:{1},shim:{2},deps:{3},baseUrl:\"{4}\",waitSeconds:0,enforceDefine:true}});", text, text2, text3, text4, SPHttpUtility.EcmaScriptStringLiteralEncode(baseUrl));
		ULS.SendTraceTag(6890692u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "ModuleLink generated the RequireJS config block: '{0}'", text5);
		return text5;
	}

	private static string GetCulture(ResourceManifest manifest, bool isLocalManifest)
	{
		string text = null;
		string[] cultures = manifest.Resources.Cultures;
		if (cultures != null && cultures.Length > 0)
		{
			CultureInfo cultureInfo = CultureInfo.CurrentUICulture;
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DebugOnlyCookieRedirect))
			{
				string value = SPRequestParameterUtility.GetValue<string>(SPContext.Current.HttpRequestContext.Request, "market");
				if (!string.IsNullOrEmpty(value))
				{
					cultureInfo = new CultureInfo(value);
				}
			}
			bool flag = false;
			bool flag2 = cultureInfo.LCID != 1033;
			while (!flag && cultureInfo != null)
			{
				text = cultureInfo.Name.ToLowerInvariant();
				flag = manifest.Resources.HasCulture(text);
				if (!flag)
				{
					cultureInfo = (isLocalManifest ? null : ((cultureInfo == cultureInfo.Parent) ? null : cultureInfo.Parent));
					if (cultureInfo == null && flag2)
					{
						ULS.SendTraceTag(7205337u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "Could not find locale specific resources for locale '{0}', attempt to fall-back on en-us.", text);
						cultureInfo = new CultureInfo(1033);
						flag2 = false;
					}
				}
			}
			if (!flag)
			{
				text = cultures[0];
				ULS.SendTraceTag(7205336u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Unexpected, "Could not find en-us resources, will fall-back on '{0}'.", text);
			}
			else
			{
				ULS.SendTraceTag(7205338u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Monitorable, "Found locale specific resources: '{0}'.", text);
			}
		}
		if (!string.IsNullOrEmpty(text) && isLocalManifest)
		{
			CultureInfo cultureInfo2 = new CultureInfo(text);
			return cultureInfo2.LCID.ToString();
		}
		return text;
	}

	private static string GetScriptUrl(ResourceManifest manifest, string scriptPath)
	{
		if (UsingRedirectCookie || manifest.Cdns != null)
		{
			return scriptPath;
		}
		return ScriptLink.GetScriptUrl(scriptPath, localizable: false);
	}

	private static ResourceManifest DeserializeResourceManifest(string fileContents, string fileLocation)
	{
		ResourceManifest resourceManifest = null;
		try
		{
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			return javaScriptSerializer.Deserialize<ResourceManifest>(fileContents);
		}
		catch (ArgumentException ex)
		{
			ULS.SendExceptionTag(7120347u, ULSCat.msoulscat_WSS_WebControls, ex, "Failed to load a resource manifest from '{0}' because the response could not be interpreted as JSON.", fileLocation);
			throw;
		}
		catch (InvalidOperationException ex2)
		{
			ULS.SendExceptionTag(7120348u, ULSCat.msoulscat_WSS_WebControls, ex2, "Failed to load a resource manifest from '{0}' because the JSON response does not appear to be a valid ResourceManifest object.", fileLocation);
			throw;
		}
	}

	internal static ResourceManifest GetResourceManifest(string name, out bool isLocalManifest, bool bypassCache = false)
	{
		ResourceManifest retval = null;
		isLocalManifest = false;
		if (!string.IsNullOrEmpty(name))
		{
			name = name.ToLowerInvariant();
			string text = name + ".json";
			if (UsingRedirectCookie)
			{
				Uri relativeUri = new Uri(text, UriKind.Relative);
				Uri manifestUri = new Uri(RedirectCookieUri, relativeUri);
				retval = LoadResourceManifestFromUri(manifestUri, disableCertificateValidation: true);
			}
			if (retval == null && SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ManifestServer))
			{
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetManifestForProject", TaggingUtilities.ReserveTag(7439181u), TaggingUtilities.ReserveTag(7439182u), TaggingUtilities.ReserveTag(7439183u));
				string resourceManifestFromService = SPManifests.GetResourceManifestFromService(name);
				if (!string.IsNullOrEmpty(resourceManifestFromService))
				{
					retval = DeserializeResourceManifest(resourceManifestFromService, name);
				}
				if (retval != null)
				{
					sPReliabilityMonitor.Success();
				}
				else
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7439184u), "Could not find manifest for project: " + name);
				}
			}
			if (retval == null)
			{
				if (bypassCache || !resourceManifestCache.TryGetValue(name, out retval))
				{
					string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath("template\\manifests", SPUtility.ContextCompatibilityLevel);
					string fullFilePath = Path.Combine(versionedGenericSetupPath, text);
					retval = LoadResourceManifestFromJsonFile(fullFilePath);
					resourceManifestCache[name] = retval;
				}
				isLocalManifest = true;
			}
		}
		return retval;
	}

	private static ResourceManifest LoadResourceManifestFromJsonFile(string fullFilePath)
	{
		ResourceManifest resourceManifest = null;
		try
		{
			using StreamReader streamReader = new StreamReader(fullFilePath);
			string fileContents = streamReader.ReadToEnd();
			return DeserializeResourceManifest(fileContents, fullFilePath);
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendExceptionTag(6890696u, ULSCat.msoulscat_WSS_WebControls, ex, "Failed to load a resource manifest from the file '{0}' because the file did not exist.", fullFilePath);
			throw;
		}
		catch (IOException ex2)
		{
			ULS.SendExceptionTag(6890697u, ULSCat.msoulscat_WSS_WebControls, ex2, "Failed to load a resource manifest from the file '{0}' because of a general I/O error.", fullFilePath);
			throw;
		}
	}

	private static ResourceManifest LoadResourceManifestFromUri(Uri manifestUri, bool disableCertificateValidation = false)
	{
		ResourceManifest result = null;
		HttpWebRequest httpWebRequest = (HttpWebRequest)SPWebRequest.SafeCreate(manifestUri, SPContext.Current, typeof(ModuleLink), "static");
		if (httpWebRequest != null)
		{
			httpWebRequest.CachePolicy = new HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore);
			if (disableCertificateValidation && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DebugOnlyCookieRedirect))
			{
				httpWebRequest.ServerCertificateValidationCallback = (RemoteCertificateValidationCallback)Delegate.Combine(httpWebRequest.ServerCertificateValidationCallback, (RemoteCertificateValidationCallback)((object sender, X509Certificate certificate, X509Chain chain, SslPolicyErrors sslPolicyErrors) => true));
			}
			try
			{
				using WebResponse webResponse = httpWebRequest.GetResponse();
				using Stream stream = webResponse.GetResponseStream();
				using StreamReader streamReader = new StreamReader(stream);
				string fileContents = streamReader.ReadToEnd();
				result = DeserializeResourceManifest(fileContents, manifestUri.ToString());
			}
			catch (InvalidOperationException ex)
			{
				ULS.SendExceptionTag(7120349u, ULSCat.msoulscat_WSS_WebControls, ex, "Failed to load a resource manifest from the URI '{0}' because of a network error.", manifestUri);
				throw;
			}
		}
		else
		{
			ULS.SendTraceTag(7120350u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Unexpected, "Failed to load a resource manifest from the URI '{0}' because the WebRequest could not be created.", manifestUri);
		}
		return result;
	}
}
