using System;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal;

public class SharedWithUs : UnsecuredLayoutsPageBase
{
	protected PlaceHolder webpartContainer;

	private SPPageReliabilityMonitor monitor;

	private string pageName = "GroupsSharedWithUs";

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
			GroupSharedWithUsWebPart groupSharedWithUsWebPart = TryCreateGroupSharedWithUsWebPart();
			if (groupSharedWithUsWebPart != null)
			{
				webpartContainer.Controls.Add(groupSharedWithUsWebPart);
			}
			base.CreateChildControls();
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "CreateChildControls", Context, TaggingUtilities.ReserveTag(8704130u));
			throw;
		}
	}

	protected override void OnPreInit(EventArgs e)
	{
		monitor = new SPPageReliabilityMonitor(pageName, TaggingUtilities.ReserveTag(7886979u), TaggingUtilities.ReserveTag(7886980u), TaggingUtilities.ReserveTag(7886981u), TaggingUtilities.ReserveTag(8704131u));
		try
		{
			base.OnPreInit(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnPreInit", Context, TaggingUtilities.ReserveTag(8704132u));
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
			monitor.UnexpectedFailure(ex, "OnInit", Context, TaggingUtilities.ReserveTag(8704133u));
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
			monitor.UnexpectedFailure(ex, "OnInitComplete", Context, TaggingUtilities.ReserveTag(8704134u));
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
			monitor.UnexpectedFailure(ex, "OnPreLoad", Context, TaggingUtilities.ReserveTag(8704135u));
			throw;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			base.OnLoad(e);
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(ex, "OnLoad", Context, TaggingUtilities.ReserveTag(8704136u));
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
			monitor.UnexpectedFailure(ex, "OnLoadComplete", Context, TaggingUtilities.ReserveTag(8704137u));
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
			monitor.UnexpectedFailure(ex, "OnPreRender", Context, TaggingUtilities.ReserveTag(8704138u));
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
			monitor.UnexpectedFailure(ex, "OnPreRenderComplete", Context, TaggingUtilities.ReserveTag(8704139u));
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
			monitor.UnexpectedFailure(ex, "OnSaveStateComplete", Context, TaggingUtilities.ReserveTag(8704140u));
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
			monitor.UnexpectedFailure(ex, "OnRender", Context, TaggingUtilities.ReserveTag(8704141u));
			throw;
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
			monitor.UnexpectedFailure(ex, "OnUnload", Context, TaggingUtilities.ReserveTag(8704142u));
			throw;
		}
	}

	private GroupSharedWithUsWebPart TryCreateGroupSharedWithUsWebPart()
	{
		GroupSharedWithUsWebPart result = null;
		Guid result2;
		if (SPContext.Current == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7886982u), "SharedWithUsPageRender: SPContext.Current is null");
		}
		else if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupsSharedWithUs))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7886983u), "SharedWithUsPageRender: GroupsSharedWithUs flight is off");
			string groupDocumentsFullUrl = GroupsUtility.GetGroupDocumentsFullUrl();
			SPUtility.Redirect(groupDocumentsFullUrl, SPRedirectFlags.Static, Context);
		}
		else if (!(SPContext.Current.Web.AllProperties["GroupId"] is string input))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7886984u), "SharedWithUsPageRender: GroupId web property is null");
		}
		else if (!Guid.TryParse(input, out result2))
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7886985u), "SharedWithUsPageRender: GroupId web property is not a valid Guid");
		}
		else if (result2 == Guid.Empty)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7886986u), "SharedWithUsPageRender: GroupId web property is the empty Guid");
		}
		else
		{
			SPList groupDocumentList = GroupsUtility.GetGroupDocumentList(SPContext.Current.Web);
			if (groupDocumentList == null)
			{
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7886987u), "SharedWithUsPageRender: Group document list is null");
			}
			else
			{
				SPView defaultView = groupDocumentList.DefaultView;
				int baseTemplate = (int)groupDocumentList.BaseTemplate;
				if (int.TryParse(defaultView.BaseViewID, out var result3))
				{
					XsltListViewWebPart xsltListViewWebPart = GroupsUtility.CreateXsltListViewWebPart(groupDocumentList);
					if (xsltListViewWebPart == null)
					{
						monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7886988u), "SharedWithUsPageRender: XsltListViewWebPart is null");
					}
					else
					{
						result = new GroupSharedWithUsWebPart(result2, xsltListViewWebPart, baseTemplate, result3);
					}
				}
				else
				{
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7886989u), "SharedWithUsPageRender: Couldn't parse group doclib baseViewIDs");
				}
			}
		}
		return result;
	}
}
