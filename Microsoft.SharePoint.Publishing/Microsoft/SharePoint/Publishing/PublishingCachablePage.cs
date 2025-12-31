using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents the base class used for all page layouts and .aspx pages that use new performance enhancements in the <see cref="N:Microsoft.SharePoint.Publishing" /> namespace.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class PublishingCachablePage : WebPartPage, IFlushSupportedPage
{
	bool IFlushSupportedPage.CanUseAfterFlush
	{
		get
		{
			HttpContext current = HttpContext.Current;
			if (current == null || !current.Response.Buffer || DeltaPage.IsRenderingDelta(this))
			{
				return false;
			}
			if (PublishingHttpModule.IsContextPageForOutputCache())
			{
				return false;
			}
			return true;
		}
	}

	private event Action<HtmlTextWriter> flushHandlers;

	event Action<HtmlTextWriter> IFlushSupportedPage.AfterFlushHandlers
	{
		add
		{
			flushHandlers += value;
		}
		remove
		{
			flushHandlers -= value;
		}
	}

	internal static void SetContextProperties()
	{
		if (string.IsNullOrEmpty(HttpContext.Current.Items["ContextPropertiesSet"] as string))
		{
			HttpContext.Current.Items["ContextPropertiesSet"] = "true";
			PublishingHttpModule.DisableWSSCacheHeaders();
		}
	}

	internal static DisplayControlModes DetermineDisplayControlModes()
	{
		return DetermineDisplayControlModes(updateSPContext: true);
	}

	internal static DisplayControlModes DetermineDisplayControlModes(bool updateSPContext)
	{
		DisplayControlModes displayControlModes = new DisplayControlModes();
		displayControlModes.displayMode = SPControlMode.Display;
		displayControlModes.controlMode = SPControlMode.Display;
		if (HttpContext.Current.Request.Form["MSOLayout_InDesignMode"] == "1")
		{
			displayControlModes.displayMode = SPControlMode.Edit;
		}
		else
		{
			string text = HttpContext.Current.Request.QueryString["DisplayMode"];
			if (!string.IsNullOrEmpty(text) && string.Compare(text, "DESIGN", StringComparison.OrdinalIgnoreCase) == 0)
			{
				displayControlModes.displayMode = SPControlMode.Edit;
			}
		}
		if (ConsoleUtilities.GetPersonalizationScopeFromCurrentPage() != PersonalizationScope.User)
		{
			HttpRequest request = HttpContext.Current.Request;
			displayControlModes.controlMode = ((!(request.Form.Get("MSOAuthoringConsole_FormContext") == "1")) ? SPControlMode.Display : SPControlMode.Edit);
			if (displayControlModes.controlMode == SPControlMode.Display && request.QueryString.Get("ControlMode") == "Edit")
			{
				displayControlModes.controlMode = SPControlMode.Edit;
			}
		}
		if (updateSPContext)
		{
			SPContext.Current.FormContext.FormMode = displayControlModes.controlMode;
		}
		return displayControlModes;
	}

	/// <summary>Raises the pre-initialization event.</summary>
	/// <param name="e">A System.EventArgs object that contains information about the event.</param>
	protected override void OnPreInit(EventArgs e)
	{
		base.OnPreInit(e);
		base.MainContentID = ((SPContext.Current.Web.UIVersion >= 15) ? "PlaceHolderMain" : null);
		SetContextProperties();
	}

	protected override void RenderChildren(HtmlTextWriter writer)
	{
		base.RenderChildren(writer);
		Action<HtmlTextWriter> action = this.flushHandlers;
		if (action == null)
		{
			return;
		}
		HttpResponse response = HttpContext.Current.Response;
		AfterFlushResponseFilterStream afterFlushResponseFilterStream = (AfterFlushResponseFilterStream)(response.Filter = new AfterFlushResponseFilterStream(response.Filter, response.ContentEncoding));
		if (((IFlushSupportedPage)this).CanUseAfterFlush)
		{
			try
			{
				response.Flush();
			}
			catch (HttpException ex)
			{
				ULS.SendTraceTag(7222661u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Failed to flush Http response: {0}", ex.Message);
			}
		}
		afterFlushResponseFilterStream.DisableFiltering = true;
		action(writer);
		afterFlushResponseFilterStream.SendClosingTags();
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.PublishingCache" /> object.</summary>
	public PublishingCachablePage()
	{
	}
}
