using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[NonVisualControl]
[ParseChildren(ChildrenAsProperties = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MetadataHierarchyDataSourceControl : HierarchicalDataSourceControl, IHierarchicalDataSource
{
	private string underlyingSPHierarchyDataSourceId;

	private SPHierarchyDataSourceControl underlyingSPHierarchyDSControl;

	private MetadataHierarchyDataSource metaDataHierarchyDataSource;

	private static readonly object EventDataSourceChanged = new object();

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	[IDReferenceProperty(typeof(SPHierarchyDataSourceControl))]
	public string SPHierarchyDataSourceId
	{
		get
		{
			return underlyingSPHierarchyDataSourceId;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				underlyingSPHierarchyDataSourceId = string.Empty;
			}
			else
			{
				underlyingSPHierarchyDataSourceId = value;
			}
		}
	}

	internal SPHierarchyDataSourceControl UnderlyingSPDataSource
	{
		get
		{
			if (underlyingSPHierarchyDSControl == null && !string.IsNullOrEmpty(SPHierarchyDataSourceId))
			{
				underlyingSPHierarchyDSControl = NamingContainer.FindControl(SPHierarchyDataSourceId) as SPHierarchyDataSourceControl;
			}
			if (underlyingSPHierarchyDSControl == null)
			{
				underlyingSPHierarchyDSControl = new SPHierarchyDataSourceControl();
			}
			return underlyingSPHierarchyDSControl;
		}
	}

	internal MetadataHierarchyDataSource DataSource
	{
		get
		{
			if (metaDataHierarchyDataSource == null)
			{
				metaDataHierarchyDataSource = new MetadataHierarchyDataSource(UnderlyingSPDataSource);
			}
			return metaDataHierarchyDataSource;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPWeb" />
	/// .</returns>
	public SPWeb Web => UnderlyingSPDataSource.Web;

	public string AdditionalQueryString { get; set; }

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

	internal void ResetUnderlyingSPDataSourceContext()
	{
		UnderlyingSPDataSource.Web = MetadataNavigationContext.Current.Web;
		UnderlyingSPDataSource.ShowListChildren = true;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.MetadataHierarchyDataSourceControl" /> object.</summary>
	public MetadataHierarchyDataSourceControl()
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.MetadataHierarchyDataSourceControl" /> object based on an underlying <see cref="T:Microsoft.SharePoint.WebControls.SPHierarchyDataSourceControl" /> object.</summary>
	/// <param name="underlyingSPHierarchyDataSource"></param>
	public MetadataHierarchyDataSourceControl(SPHierarchyDataSourceControl underlyingSPHierarchyDataSource)
	{
		CommonUtilities.ConfirmNotNull(underlyingSPHierarchyDataSource, "underlyingSPHierarchyDataSource");
		underlyingSPHierarchyDSControl = underlyingSPHierarchyDataSource;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		string key = "_spNavigateHierarchyEx";
		if (!SPPageContentManager.IsStartupScriptRegistered(Page, typeof(MetadataHierarchyDataSourceControl), key))
		{
			string script = "\r\nfunction _spNavigateHierarchyEx(nodeDiv, dataSourceId, dataPath, url, listInContext, type, additionalQString) {\r\n    CoreInvoke('SetAdditionalNavigateHierarchyQString', additionalQString);\r\n    g_originalSPNavigateFunc(nodeDiv, dataSourceId, dataPath, url, listInContext, type);\r\n}\r\n\r\ng_originalSPNavigateFunc = _spNavigateHierarchy;\r\n_spNavigateHierarchy = _spNavigateHierarchyEx;\r\n";
			SPPageContentManager.RegisterStartupScript(Page, typeof(MetadataHierarchyDataSourceControl), key, script);
		}
		base.OnLoad(e);
	}

	protected override void OnInit(EventArgs e)
	{
		MetadataNavigationContext.Current.HierarchyDataSourceControl = this;
		base.OnInit(e);
	}

	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.HierarchicalDataSourceView" />
	/// .</returns>
	/// <param name="viewName"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override HierarchicalDataSourceView GetHierarchicalView(string viewName)
	{
		return DataSource.GetHierarchicalView(viewName);
	}
}
