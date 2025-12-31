using System;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

public class GroupsDocuments : UnsecuredLayoutsPageBase
{
	protected PlaceHolder webpartContainer;

	private XsltListViewWebPart xsltListViewWebPart;

	private SPPageReliabilityMonitor monitor;

	private string pageName = "GroupsDocuments";

	private void CreateXsltListViewWebPart()
	{
		SPList groupDocumentList = GroupsUtility.GetGroupDocumentList(SPContext.Current.Web);
		if (groupDocumentList == null)
		{
			ULS.SendTraceTag(7439261u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.Medium, "GroupContentControl - Group document list is null.");
			SPReliabilityMonitorBase.WriteFailureTag(7439262u, "GroupContentControl - Group document list is null");
			throw new SPException(SPUtility.GetLocalizedString("$Resources:spscore,UnifiedGroups_ErrorNotGroup;", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
		}
		xsltListViewWebPart = GroupsUtility.CreateXsltListViewWebPart(groupDocumentList);
		webpartContainer.Controls.Add(xsltListViewWebPart);
		string script = "window.OverrideBreadcrumbRoot = true;";
		SPPageContentManager.RegisterStartupScript(Page, typeof(XsltListViewWebPart), "OverrideBreadcrumbRoot", script);
	}

	public override void Dispose()
	{
		base.Dispose();
		if (monitor != null)
		{
			monitor.Dispose();
		}
	}

	protected override void CreateChildControls()
	{
		try
		{
			CreateXsltListViewWebPart();
			base.CreateChildControls();
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "CreateChildControls", Context, TaggingUtilities.ReserveTag(8192977u));
			throw;
		}
	}

	protected override void OnPreInit(EventArgs e)
	{
		monitor = new SPPageReliabilityMonitor(pageName, TaggingUtilities.ReserveTag(7439263u), TaggingUtilities.ReserveTag(7439264u), TaggingUtilities.ReserveTag(8241431u), TaggingUtilities.ReserveTag(8241432u));
		try
		{
			base.OnPreInit(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnPreInit", Context, TaggingUtilities.ReserveTag(8192981u));
			throw;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		try
		{
			base.OnInit(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnInit", Context, TaggingUtilities.ReserveTag(8192983u));
			throw;
		}
	}

	protected override void OnInitComplete(EventArgs e)
	{
		try
		{
			base.OnInitComplete(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnInitComplete", Context, TaggingUtilities.ReserveTag(8246363u));
			throw;
		}
	}

	protected override void OnPreLoad(EventArgs e)
	{
		try
		{
			base.OnPreLoad(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnPreLoad", Context, TaggingUtilities.ReserveTag(8192979u));
			throw;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			base.OnLoad(e);
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU25) && !GroupsUtility.IsGroupSite(SPContext.Current))
			{
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8762324u), "GroupsDocumentsPage - Not a group site");
				throw new SPException(SPUtility.GetLocalizedString("$Resources:spscore,UnifiedGroups_ErrorNotGroup;", null, checked((uint)CultureInfo.CurrentUICulture.LCID)));
			}
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnLoad", Context, TaggingUtilities.ReserveTag(7976290u));
			throw;
		}
	}

	protected override void OnLoadComplete(EventArgs e)
	{
		try
		{
			base.OnLoadComplete(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnLoadComplete", Context, TaggingUtilities.ReserveTag(8246364u));
			throw;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		try
		{
			base.OnPreRender(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnPreRender", Context, TaggingUtilities.ReserveTag(8192985u));
			throw;
		}
	}

	protected override void OnPreRenderComplete(EventArgs e)
	{
		try
		{
			base.OnPreRenderComplete(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnPreRenderComplete", Context, TaggingUtilities.ReserveTag(8246365u));
			throw;
		}
	}

	protected override void OnSaveStateComplete(EventArgs e)
	{
		try
		{
			base.OnSaveStateComplete(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnSaveStateComplete", Context, TaggingUtilities.ReserveTag(8246366u));
			throw;
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		try
		{
			base.Render(writer);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnRender", Context, TaggingUtilities.ReserveTag(7976320u));
			throw;
		}
		if (SPContext.Current != null)
		{
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupsSharedWithUs))
			{
				SPReliabilityMonitorBase.WriteUsageTag(7910410u, "GroupsSharedWithUs flight is on.");
			}
			else
			{
				SPReliabilityMonitorBase.WriteUsageTag(7910411u, "GroupsSharedWithUs flight is off.");
			}
		}
		monitor.Success();
	}

	protected override void OnUnload(EventArgs e)
	{
		try
		{
			monitor.HandleRedirectionFailureIfNecessary(Context);
			base.OnUnload(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnUnload", Context, TaggingUtilities.ReserveTag(8246367u));
			throw;
		}
	}
}
