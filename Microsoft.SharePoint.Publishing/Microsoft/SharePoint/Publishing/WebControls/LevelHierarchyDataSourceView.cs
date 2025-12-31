using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents a single (default) view of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LevelHierarchyDataSource" /> class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class LevelHierarchyDataSourceView : HierarchicalDataSourceView
{
	private string headerText;

	private string headerTemplate;

	private int numLevels;

	private string level1StyleTemplate;

	private string level2StyleTemplate;

	private string level3StyleTemplate;

	private int numColumns;

	/// <summary>Gets or sets the text to display as a header above the contents of the data.</summary>
	/// <returns>A string that contains the header text.</returns>
	public string HeaderText
	{
		get
		{
			return headerText;
		}
		set
		{
			headerText = value;
		}
	}

	/// <summary>Gets or sets the style to use to display the header text.</summary>
	/// <returns>The name of the XSL template to be used to display the header text.</returns>
	public string HeaderTemplate
	{
		get
		{
			return headerTemplate;
		}
		set
		{
			headerTemplate = value;
		}
	}

	/// <summary>Gets or sets the number of levels for which to get data.</summary>
	public int NumLevels
	{
		get
		{
			return numLevels;
		}
		set
		{
			numLevels = value;
		}
	}

	/// <summary>Gets or sets the style to use to display items in the first level.</summary>
	/// <returns>The name of the XSL template to be used to display a Level1 level.</returns>
	public string Level1StyleTemplate
	{
		get
		{
			return level1StyleTemplate;
		}
		set
		{
			level1StyleTemplate = value;
		}
	}

	/// <summary>Gets or sets the style to use to display items in the second level.</summary>
	/// <returns>The name of the XSL template to be used to display a Level2 level.</returns>
	public string Level2StyleTemplate
	{
		get
		{
			return level2StyleTemplate;
		}
		set
		{
			level2StyleTemplate = value;
		}
	}

	/// <summary>Gets or sets the style to use to display items in the third level.</summary>
	/// <returns>The name of the XSL template to be used to display a Level3 level.</returns>
	public string Level3StyleTemplate
	{
		get
		{
			return level3StyleTemplate;
		}
		set
		{
			level3StyleTemplate = value;
		}
	}

	/// <summary>Gets or sets the number of columns used to render Levels.</summary>
	[DefaultValue(1)]
	public int NumColumns
	{
		get
		{
			return numColumns;
		}
		set
		{
			numColumns = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LevelHierarchyDataSourceView" /> object.</summary>
	protected LevelHierarchyDataSourceView()
	{
	}

	/// <summary>Abstract function that returns a collection of children that is passed to LevelElementHierarchyData.</summary>
	/// <param name="levelElementData">A LevelElementHierarchyData object whose children elements will be retrieved.</param>
	public abstract IHierarchicalEnumerable GetChildren(LevelElementHierarchyData levelElementData);

	/// <summary>Gets the first level of LevelElements. These elements are child Level elements of the root node. Derived views must override in order get the relevant data for that view.</summary>
	/// <param name="rootElementData">A RootElementData class representing the root element of the data rendered by the LevelHierarchy webparts.</param>
	public abstract IHierarchicalEnumerable GetRootLevelElements(RootElementData rootElementData);
}
