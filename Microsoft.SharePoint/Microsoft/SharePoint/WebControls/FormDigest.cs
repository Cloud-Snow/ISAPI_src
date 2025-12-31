using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Inserts a security validation within the form of an .aspx page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[NonVisualControl]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:FormDigest runat=\"server\" />")]
public class FormDigest : SPControl
{
	internal const string UpdateDigestOnLoadKey = "_UpdateDigestOnLoadKey";

	private bool m_fRegistered;

	private bool m_forceRender;

	private bool isForPostCacheSubstitution;

	private bool mayBeStoredInOutputCache = MayBeStoredInOutputCache;

	private string m_digestValue;

	public bool ForceRender
	{
		get
		{
			return m_forceRender;
		}
		set
		{
			m_forceRender = value;
		}
	}

	internal static bool MayBeStoredInOutputCache
	{
		get
		{
			bool flag = SPContext.Current != null && !SPContext.Current.UseDefaultCachePolicy;
			if (flag)
			{
				ULS.SendTraceTag(3691597u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "The FormDigest may be stored in the output cache.");
				if (SPContext.Current.ContextPageInfo != null && SPContext.Current.ContextPageInfo.ItemId != 0 && SPContext.Current.FileLevel != SPFileLevel.Published)
				{
					if (SPContext.Current.FileLevel == SPFileLevel.Checkout)
					{
						ULS.SendTraceTag(3691598u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "The current item is checked out and form digest will not be stored in the output cache.");
						flag = false;
					}
					else if (SPContext.Current.ContextPageInfo.BasePermissions.HasValue && (SPContext.Current.ContextPageInfo.BasePermissions.Value & SPBasePermissions.EditListItems) != 0)
					{
						ULS.SendTraceTag(3691599u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Verbose, "The current user could edit the item and form digest will not be stored in the output cache.");
						flag = false;
					}
				}
			}
			return flag;
		}
	}

	/// <summary>Gets the value of the security validation that is inserted in the .aspx file. </summary>
	/// <returns>A string that contains the value of the security validation without any HTML.</returns>
	public string DigestValue
	{
		get
		{
			if (m_digestValue == null)
			{
				if (Context == null)
				{
					return string.Empty;
				}
				SPWeb web = null;
				try
				{
					web = SPControl.GetContextWeb(Context);
				}
				catch
				{
				}
				m_digestValue = RenderCore(web);
			}
			return m_digestValue;
		}
	}

	internal FormDigest(FormDigest copyFrom, bool isForPostCacheSubstitution)
	{
		if (copyFrom == null)
		{
			throw new ArgumentNullException("copyFrom");
		}
		this.isForPostCacheSubstitution = isForPostCacheSubstitution;
		m_fRegistered = copyFrom.m_fRegistered;
		m_forceRender = copyFrom.m_forceRender;
		ForceRender = copyFrom.ForceRender;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FormDigest" /> class.</summary>
	public FormDigest()
	{
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (Page.Items[typeof(FormDigest)] == null)
		{
			Page.Items[typeof(FormDigest)] = this;
		}
	}

	internal static FormDigest GetCurrent(Page page)
	{
		if (page == null)
		{
			return null;
		}
		return page.Items[typeof(FormDigest)] as FormDigest;
	}

	/// <param name="page"></param>
	public static void RegisterDigestUpdateClientScriptBlockIfNeeded(Page page)
	{
		RegisterDigestUpdateClientScriptBlockIfNeeded(null, page);
	}

	public static void RegisterDigestUpdateClientScriptBlockIfNeeded(Control ctrl, Page page)
	{
		if (SPContext.Current.Site.WebApplication.FormDigestSettings.Enabled)
		{
			double num = SPContext.Current.Site.WebApplication.FormDigestSettings.Timeout.TotalMilliseconds;
			if (num > 2147483647.0)
			{
				num = 2147483647.0;
			}
			int num2 = Convert.ToInt32(num * 0.8);
			if (!SPPageContentManager.IsOnSubmitStatementRegistered(page, typeof(FormDigest), "SPFormDigestUpdaterSubmitHandler"))
			{
				SPPageContentManager.RegisterOnSubmitStatement(page, typeof(FormDigest), "SPFormDigestUpdaterSubmitHandler", "UpdateFormDigest('" + SPEncode.ScriptEncode(SPContext.Current.Web.ServerRelativeUrl) + "', " + num2.ToString(CultureInfo.InvariantCulture) + ");");
				ScriptLink.Register(ctrl, page, "init.js", SPUtility.ContextCompatibilityLevel < 15, defer: false);
				SPPageContentManager.RegisterStartupScript(page, typeof(FormDigest), "FormDigestRefreshInterval", "var _spFormDigestRefreshInterval = " + num2.ToString(CultureInfo.InvariantCulture) + ";");
			}
		}
	}

	internal static void DisableOutputCachingForRequest(HttpContext context)
	{
		context.Items["DontMarkForCache"] = "true";
		SPContext.Current.UseDefaultCachePolicy = true;
		if (context.Items.Contains("CacheDetails"))
		{
			context.Items.Remove("CacheDetails");
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Page.Form != null)
		{
			if (Page.Items["FormDigestRegistered"] == null)
			{
				SPPageContentManager.RegisterHiddenField(Page, "__REQUESTDIGEST", mayBeStoredInOutputCache ? string.Empty : DigestValue);
				RegisterDigestUpdateClientScriptBlockIfNeeded(this, Page);
				Page.Items["FormDigestRegistered"] = true;
			}
			m_fRegistered = true;
		}
	}

	/// <summary>Sends the content of the control to the specified HtmlTextWriter object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (mayBeStoredInOutputCache && !isForPostCacheSubstitution)
		{
			FormDigestPostCacheSubstitution formDigestPostCacheSubstitution = new FormDigestPostCacheSubstitution(this);
			formDigestPostCacheSubstitution.RenderAndRegisterSubstitutionCallbackHandler(Context);
			return;
		}
		using (SPControl.NewSPMonitoredScope("FormDigest Control Render"))
		{
			if (Context == null)
			{
				return;
			}
			if (!m_fRegistered || ForceRender)
			{
				if (!ForceRender)
				{
					SPPageContentManager.RegisterHiddenField(Page, "__REQUESTDIGEST", mayBeStoredInOutputCache ? string.Empty : DigestValue);
				}
				else
				{
					output.Write("<input type=\"hidden\" name=\"");
					output.Write(SPHttpUtility.NoEncode("__REQUESTDIGEST"));
					output.Write("\" value=\"");
					output.Write(mayBeStoredInOutputCache ? string.Empty : DigestValue);
					output.Write("\" />");
				}
			}
			if (mayBeStoredInOutputCache)
			{
				m_digestValue = null;
				output.Write("<script type=\"text/javascript\">//<![CDATA[\r\n        var formDigestElement = document.getElementsByName('" + SPHttpUtility.NoEncode("__REQUESTDIGEST") + "')[0];\r\n        if (!((formDigestElement == null) || (formDigestElement.tagName.toLowerCase() != 'input') || (formDigestElement.type.toLowerCase() != 'hidden') ||\r\n            (formDigestElement.value == null) || (formDigestElement.value.length <= 0)))\r\n        {\r\n            formDigestElement.value = '" + DigestValue + "';" + ((SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.UIVersion <= 4) ? "g_updateFormDigestPageLoaded" : "_spPageContextInfo.updateFormDigestPageLoaded") + " = new Date();\r\n        }\r\n        //]]>\r\n        </script>");
			}
		}
	}

	private string RenderCore(SPWeb web)
	{
		SPRequest sPRequest = null;
		bool flag = web == null;
		try
		{
			sPRequest = ((web == null) ? SPFarm.Request : web.Request);
			SPStringCallback sPStringCallback = new SPStringCallback();
			sPRequest.RenderFormDigest(base.PageUri.ToString(), sPStringCallback);
			return sPStringCallback.StringResult;
		}
		finally
		{
			if (flag)
			{
				sPRequest?.Dispose();
			}
		}
	}
}
