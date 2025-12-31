using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the DataSource control that supplies data used to render the Variation Flag control.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[NonVisualControl]
[Obsolete("Use of this control is not recommended - use the Variations Client Side OM instead", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:VariationDataSource  runat=server></{0}:VariationDataSource >")]
public sealed class VariationDataSource : HierarchicalDataSourceControl, IDataSource
{
	private const string DefaultViewName = "DefaultView";

	private static readonly object EventDataSourceChanged = new object();

	private VariationHierarchicalDataSourceView view;

	private VariationDataSourceView flatView;

	private string filter;

	private VariationsLabelMenuConfiguration labelmenuconfig = VariationsLabelMenuConfiguration.LinkToPeers;

	/// <summary>Gets and sets the configuration on how the URL links are generated for Variation peers.</summary>
	public int LabelMenuConfiguration
	{
		get
		{
			return (int)labelmenuconfig;
		}
		set
		{
			int num = 0;
			num = value;
			try
			{
				labelmenuconfig = (VariationsLabelMenuConfiguration)num;
			}
			catch (InvalidCastException)
			{
				labelmenuconfig = VariationsLabelMenuConfiguration.LinkToPeers;
				ULS.SendTraceTag(947549293u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "VariationDataSource.LabelMenuConfiguration: Invalid configuration value given. Default applied.");
			}
			catch (FormatException)
			{
				labelmenuconfig = VariationsLabelMenuConfiguration.LinkToPeers;
				ULS.SendTraceTag(947549294u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "VariationDataSource.LabelMenuConfiguration: Invalid configuration value given. Default applied.");
			}
			catch (ArgumentException)
			{
				labelmenuconfig = VariationsLabelMenuConfiguration.LinkToPeers;
				ULS.SendTraceTag(947549295u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "VariationDataSource.LabelMenuConfiguration: Invalid configuration value given. Default applied.");
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string FieldName
	{
		get
		{
			return GetView().FieldName;
		}
		set
		{
			GetView().FieldName = value;
		}
	}

	/// <summary>Regular expression filter that Microsoft Office SharePoint Server 2007 uses to include values returned from this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.VariationDataSource" /> object.</summary>
	public string Filter
	{
		get
		{
			if (!string.IsNullOrEmpty(filter))
			{
				return filter;
			}
			return string.Empty;
		}
		set
		{
			filter = value;
		}
	}

	/// <summary>Implements the standard IDataSource.DataSourceChanged event, which occurs when a data source control has changed in some way that affects data-bound controls.</summary>
	public event EventHandler DataSourceChanged
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		add
		{
			base.Events.AddHandler(EventDataSourceChanged, value);
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		remove
		{
			base.Events.RemoveHandler(EventDataSourceChanged, value);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.VariationDataSource" /> class.</summary>
	public VariationDataSource()
	{
	}

	/// <summary>Gets a collection of names that represent the list of DataSourceView objects associated with the DataSourceControl.</summary>
	/// <returns>An ICollection that contains the names of the DataSourceViews associated with this DataSourceControl.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public ICollection GetViewNames()
	{
		ArrayList arrayList = new ArrayList(1);
		arrayList.Add("DefaultView");
		return arrayList;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public DataSourceView GetView(string viewName)
	{
		if (viewName == null || (viewName.Length != 0 && viewName != "DefaultView"))
		{
			throw new ArgumentException(viewName);
		}
		if (flatView == null)
		{
			switch (labelmenuconfig)
			{
			case VariationsLabelMenuConfiguration.LinkToPeers:
				flatView = new VariationDefaultDataSourceView(this, viewName);
				break;
			case VariationsLabelMenuConfiguration.LinkToParent:
				flatView = new VariationParentsDataSourceView(this, viewName);
				break;
			case VariationsLabelMenuConfiguration.LinkToTopSite:
				flatView = new VariationTopSitesDataSourceView(this, viewName);
				break;
			default:
				flatView = new VariationDefaultDataSourceView(this, viewName);
				break;
			}
		}
		flatView.Filter = Filter;
		return flatView;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override HierarchicalDataSourceView GetHierarchicalView(string viewName)
	{
		if (viewName == null || (viewName.Length != 0 && viewName != "DefaultView"))
		{
			throw new ArgumentException(viewName);
		}
		return GetView();
	}

	internal VariationHierarchicalDataSourceView GetView()
	{
		if (view == null)
		{
			switch (labelmenuconfig)
			{
			case VariationsLabelMenuConfiguration.LinkToPeers:
				view = new VariationHierarchicalDefaultDataSourceView();
				break;
			case VariationsLabelMenuConfiguration.LinkToParent:
				view = new VariationHierarchicalParentsDataSourceView();
				break;
			case VariationsLabelMenuConfiguration.LinkToTopSite:
				view = new VariationHierarchicalTopSitesDataSourceView();
				break;
			default:
				view = new VariationHierarchicalDefaultDataSourceView();
				break;
			}
		}
		view.Filter = Filter;
		return view;
	}
}
