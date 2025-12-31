using System;
using System.Web.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.DocumentManagement.MetadataNavigation;

internal class MetadataHierarchyDataSource : IHierarchicalDataSource, IDisposable
{
	private SPHierarchyDataSourceControl underlyingSPHierarchyDSControl;

	private SPHierarchyDataSourceControl UnderlyingSPDataSource
	{
		get
		{
			if (underlyingSPHierarchyDSControl == null)
			{
				underlyingSPHierarchyDSControl = new SPHierarchyDataSourceControl();
			}
			return underlyingSPHierarchyDSControl;
		}
	}

	public SPWeb Web => UnderlyingSPDataSource.Web;

	public event EventHandler DataSourceChanged
	{
		add
		{
			((IHierarchicalDataSource)this).DataSourceChanged += value;
		}
		remove
		{
			((IHierarchicalDataSource)this).DataSourceChanged -= value;
		}
	}

	public MetadataHierarchyDataSource()
	{
	}

	public MetadataHierarchyDataSource(SPHierarchyDataSourceControl underlyingSPHierarchyDataSource)
	{
		underlyingSPHierarchyDSControl = underlyingSPHierarchyDataSource;
	}

	public HierarchicalDataSourceView GetHierarchicalView(string viewName)
	{
		HierarchicalDataSourceView hierarchicalDataSourceView = null;
		if (MetadataHierarchyDataView.IsMetadataVirtualViewPath(viewName))
		{
			return new MetadataHierarchyDataView(viewName, this, null);
		}
		HierarchicalDataSourceView hierarchicalViewPublic = UnderlyingSPDataSource.GetHierarchicalViewPublic(viewName);
		return new MetadataHierarchyDataView(viewName, this, hierarchicalViewPublic);
	}

	public void Dispose()
	{
		if (underlyingSPHierarchyDSControl != null)
		{
			underlyingSPHierarchyDSControl.Dispose();
		}
	}
}
