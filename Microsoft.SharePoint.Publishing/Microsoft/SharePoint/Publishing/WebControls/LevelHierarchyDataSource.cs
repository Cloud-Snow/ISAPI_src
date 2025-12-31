using System;
using System.Collections;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Used by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LevelHierarchyWebPart" /> object  to gather data.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class LevelHierarchyDataSource : HierarchicalDataSourceControl, IDataSource
{
	/// <summary>Specifies the key for goto events.</summary>
	public static readonly object EventDataSourceChanged = new object();

	/// <summary>Gets or sets the text to display as a header above the contents of the data.</summary>
	[DefaultValue("")]
	public string HeaderText
	{
		get
		{
			return GetLevelHierarchyView().HeaderText;
		}
		set
		{
			GetLevelHierarchyView().HeaderText = value;
		}
	}

	/// <summary>Gets or sets the style used to display the header text.</summary>
	/// <returns>The name of the XSL template used to display the header text. The default value is an empty string.</returns>
	[DefaultValue("")]
	public string HeaderTemplate
	{
		get
		{
			return GetLevelHierarchyView().HeaderTemplate;
		}
		set
		{
			GetLevelHierarchyView().HeaderTemplate = value;
		}
	}

	/// <summary>Gets or sets the number of levels to get data for.</summary>
	/// <returns>An int that contains the number of levels to get data for. The default value is 3 levels</returns>
	[DefaultValue(3)]
	public int NumLevels
	{
		get
		{
			return GetLevelHierarchyView().NumLevels;
		}
		set
		{
			GetLevelHierarchyView().NumLevels = value;
		}
	}

	/// <summary>Gets or sets the number of columns used to render levels.</summary>
	/// <returns>An int that contains the number of columns used to render levels. The default is 3.</returns>
	[DefaultValue(1)]
	public int NumColumns
	{
		get
		{
			return GetLevelHierarchyView().NumColumns;
		}
		set
		{
			GetLevelHierarchyView().NumColumns = value;
		}
	}

	/// <summary>Gets or sets the style used to display items in the first-level data.</summary>
	/// <returns>The name of the XSL template used to display a first-level data style. The default value is an empty string.</returns>
	public string Level1StyleTemplate
	{
		get
		{
			return GetLevelHierarchyView().Level1StyleTemplate;
		}
		set
		{
			GetLevelHierarchyView().Level1StyleTemplate = value;
		}
	}

	/// <summary>Gets or sets the style used to display items in the second-level data style template.</summary>
	/// <returns>The name of the XSL template used to display a second-level data style. The default value is an empty string.</returns>
	public string Level2StyleTemplate
	{
		get
		{
			return GetLevelHierarchyView().Level2StyleTemplate;
		}
		set
		{
			GetLevelHierarchyView().Level2StyleTemplate = value;
		}
	}

	/// <summary>Gets or sets the style used to display items in the third-level data.</summary>
	/// <returns>The name of the XSL template to be used to display a third-level data style. The default value is an empty string.</returns>
	public string Level3StyleTemplate
	{
		get
		{
			return GetLevelHierarchyView().Level3StyleTemplate;
		}
		set
		{
			GetLevelHierarchyView().Level3StyleTemplate = value;
		}
	}

	/// <summary>Adds or removes an event handler when the data source changes.</summary>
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

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LevelHierarchyDataSource" /> class.</summary>
	public LevelHierarchyDataSource()
	{
	}

	private LevelHierarchyDataSourceView GetLevelHierarchyView()
	{
		return GetHierarchicalView("") as LevelHierarchyDataSourceView;
	}

	/// <summary>When overridden in derived classes, gets the view helper object for the IHierarchicalDataSource interface for the specified path.</summary>
	/// <returns>An object that represents the hierarchical view.</returns>
	/// <param name="viewPath">The hierarchical path of the view to retrieve. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override HierarchicalDataSourceView GetHierarchicalView(string viewPath)
	{
		throw new NotImplementedException();
	}

	/// <summary>Null implementation of the GetView method required to implement the IDataSource interface.</summary>
	/// <returns>null.</returns>
	/// <param name="viewName">The name of the view to get in an override method. Not required for null implementation.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public DataSourceView GetView(string viewName)
	{
		return null;
	}

	/// <summary>Null implementation of the GetView method required to implement IDataSource interface.</summary>
	/// <returns>null.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public ICollection GetViewNames()
	{
		return null;
	}

	/// <summary>Raises an event handler.</summary>
	/// <param name="e">A System.EventArgs object containing the event information.</param>
	protected virtual void IDataSourceOnDataSourceChanged(EventArgs e)
	{
		((EventHandler)base.Events[EventDataSourceChanged])?.Invoke(this, e);
	}
}
