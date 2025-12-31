using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:webpartbase")]
public class WebPartLoc : WebPart, IDesignTimeHtmlProvider
{
	private bool m_fUnderPortalSite = true;

	internal bool EncodeTemplateMessage = true;

	public bool InvisibleInTemplateMode;

	private bool m_fUseDefaultStylesWithDesignTimeText;

	private bool m_fRenderDesignTimeAsNormal;

	public bool TemplateMode;

	[WebPartStorage(Storage.None)]
	public LocStringId TitleLocId
	{
		get
		{
			object obj = ViewState["TitleLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["TitleLocId"] = value;
			Title = StringResourceManager.GetString(value);
		}
	}

	[WebPartStorage(Storage.None)]
	public int TitleLocIdNum
	{
		get
		{
			return (int)TitleLocId;
		}
		set
		{
			TitleLocId = (LocStringId)value;
		}
	}

	[WebPartStorage(Storage.None)]
	public LocStringId DescriptionLocId
	{
		get
		{
			object obj = ViewState["DescriptionLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["DescriptionLocId"] = value;
			Description = StringResourceManager.GetString(value);
		}
	}

	[WebPartStorage(Storage.None)]
	public int DescriptionLocIdNum
	{
		get
		{
			return (int)DescriptionLocId;
		}
		set
		{
			DescriptionLocId = (LocStringId)value;
		}
	}

	protected override bool OverflowAuto => false;

	protected bool UnderPortalSite => m_fUnderPortalSite;

	protected bool UseDefaultStylesWithDesignTimeText
	{
		get
		{
			return m_fUseDefaultStylesWithDesignTimeText;
		}
		set
		{
			m_fUseDefaultStylesWithDesignTimeText = value;
		}
	}

	public virtual string TemplatePageMessage
	{
		get
		{
			string text = string.Empty;
			if (Title != null && Title.Length > 0)
			{
				text = Title + ": ";
			}
			return text + StringResourceManager.GetString(LocStringId.WebPart_TemplateModeMessage_Label);
		}
	}

	public virtual string OutOfContextMessage
	{
		get
		{
			string text = string.Empty;
			if (Title != null && Title.Length > 0)
			{
				text = Title + ": ";
			}
			return text + StringResourceManager.GetString(LocStringId.WebPart_OutOfContext_Label);
		}
	}

	protected bool RenderDesignTimeAsNormal
	{
		get
		{
			return m_fRenderDesignTimeAsNormal;
		}
		set
		{
			m_fRenderDesignTimeAsNormal = value;
		}
	}

	protected virtual string DesignTimeHtml
	{
		get
		{
			string text = string.Empty;
			if (Title != null && Title.Length > 0)
			{
				text = Title + ": ";
			}
			return text + StringResourceManager.GetString(LocStringId.MultWebParts_DefaultDesignTimeMessage_Label);
		}
	}

	public WebPartLoc()
	{
		try
		{
			m_fUnderPortalSite = PortalContext.Current != null;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930115947u, ULSCat.msoulscat_SPS_WebParts, ULSTraceLevel.Verbose, "Exception thrown while getting PortalContext in WebPartLoc. " + ex.ToString());
			m_fUnderPortalSite = false;
		}
		base.Init += OnInit;
		base.Load += OnLoad;
		base.PreRender += OnPreRender;
	}

	internal string GetNormalDesignTimeHtml()
	{
		EventArgs e = new EventArgs();
		OnInit(e);
		OnLoad(e);
		OnPreRender(e);
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter output = new HtmlTextWriter(stringWriter);
		RenderWebPart(output);
		return stringWriter.ToString();
	}

	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		if (RenderDesignTimeAsNormal)
		{
			return GetNormalDesignTimeHtml();
		}
		string designTimeHtml = DesignTimeHtml;
		if (designTimeHtml != null && designTimeHtml.Length > 0)
		{
			base.UseDefaultStyles = UseDefaultStylesWithDesignTimeText;
			return designTimeHtml;
		}
		return null;
	}

	public virtual void RenderTemplateMode(HtmlTextWriter writer)
	{
		if (writer == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ErrorUtils_ExceptionMessage_NullString), "writer");
		}
		if (!InvisibleInTemplateMode)
		{
			writer.Write("<table width='100%' cellpadding='0' cellspacing='0' border='0' class=\"ms-ptable1\"><tr><td valign='top' class=\"ms-vb\"><span class=\"ms-black\">");
			if (EncodeTemplateMessage)
			{
				SPHttpUtility.HtmlEncode(TemplatePageMessage, writer);
			}
			else
			{
				writer.Write(TemplatePageMessage);
			}
			writer.Write("</span></td></tr></table>");
		}
	}

	public virtual void RenderOutOfContextMode(HtmlTextWriter writer)
	{
		if (writer == null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ErrorUtils_ExceptionMessage_NullString), "writer");
		}
		if (!InvisibleInTemplateMode)
		{
			writer.Write("<table width='100%' cellpadding='0' cellspacing='0' border='0' class=\"ms-ptable1\"><tr><td valign='top' class=\"ms-vb\"><span class=\"ms-black\">");
			if (EncodeTemplateMessage)
			{
				SPHttpUtility.HtmlEncode(OutOfContextMessage, writer);
			}
			else
			{
				writer.Write(TemplatePageMessage);
			}
			writer.Write("</span></td></tr></table>");
		}
	}

	public void StopProcessingRequestIfNotNeeded()
	{
		SPSCommon.StopProcessingRequestIfNotNeeded(Page);
	}

	public override string LoadResource(string strId)
	{
		return StringResourceManager.GetStringByStringId(strId, CultureInfo.CurrentUICulture);
	}

	protected void RenderPartLevelError(HtmlTextWriter writer, string strLocalizedErrorMsg)
	{
		writer.Write("<table cellpadding='0' cellspacing='0' border='0' class='ms-errorinl'><tr><td valign='top'><img alt=\"\" src=\"" + SPHttpUtility.HtmlUrlAttributeEncode(ResourceFilePath.SharedImageUrl("crit_16.gif")) + "\" hspace='2'/></td>");
		writer.Write("<td valign='top' class='ms-errorinl'>{0}</td></tr></table>", SPHttpUtility.HtmlEncode(strLocalizedErrorMsg));
	}

	protected virtual void OnInit(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
	}

	protected virtual void OnLoad(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
	}

	protected override void CreateChildControls()
	{
		StopProcessingRequestIfNotNeeded();
		base.CreateChildControls();
	}

	protected virtual void OnPreRender(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		StopProcessingRequestIfNotNeeded();
		base.RenderWebPart(writer);
	}
}
