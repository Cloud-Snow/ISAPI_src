using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Renders a hierarchical view of Web Parts and Web pages.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:TableOfContentsWebPart")]
public class TableOfContentsWebPart : LevelHierarchyWebPart, IWebPartVariationUpdate
{
	/// <summary>Represents the possible sort direction for Web Parts and Web pages.</summary>
	public enum SortDirection
	{
		/// <summary>Specifies an ascending sort.</summary>
		Asc,
		/// <summary>Specifies a descending sort.</summary>
		Desc
	}

	/// <summary>Provides constants to specify a sort field.</summary>
	public enum NavigationSortOption
	{
		/// <summary>Constant that specifies that sorting should be ordered by navigation order.</summary>
		NavigationOrder,
		/// <summary>Constant that specifies that sorting should be ordered by title.</summary>
		Title,
		/// <summary>Constant that specifies that sorting should be ordered by creation date.</summary>
		CreatedDate,
		/// <summary>Constant that specifies that sorting should be ordered by last modified date.</summary>
		LastModifiedDate
	}

	private string anchorLocation = "";

	private bool showPages = true;

	private bool includeHiddenPages;

	private bool includeHiddenWebs;

	private bool includeContentFromStartingLocation = true;

	private NavigationSortOption sortWebsBy;

	private SortDirection sortWebsByDirection;

	private NavigationSortOption sortPagesBy;

	private SortDirection sortPagesByDirection;

	/// <summary>Gets or sets the server-relative URL of the location from which to start gathering data..</summary>
	/// <returns>The default value is an empty string.</returns>
	[Category("CategoryContent")]
	[DefaultValue("")]
	[ManagedLink(Fixup = true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string AnchorLocation
	{
		get
		{
			return anchorLocation;
		}
		set
		{
			anchorLocation = value;
		}
	}

	[Category("CategoryContent")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool StartFromCurrentNode { get; set; }

	/// <summary>Gets or sets a value that indicates whether to show Web pages.</summary>
	/// <returns>The default value is true.</returns>
	[Category("CategoryContent")]
	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShowPages
	{
		get
		{
			return showPages;
		}
		set
		{
			showPages = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether to include pages that are hidden in navigation.</summary>
	/// <returns>The default value is false.</returns>
	[Category("CategoryContent")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool IncludeHiddenPages
	{
		get
		{
			return includeHiddenPages;
		}
		set
		{
			includeHiddenPages = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether to include Web sites that are hidden from navigation.</summary>
	/// <returns>The default value is false.</returns>
	[Category("CategoryContent")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool IncludeHiddenWebs
	{
		get
		{
			return includeHiddenWebs;
		}
		set
		{
			includeHiddenWebs = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether to include the starting site and pages in this site.</summary>
	/// <returns>The default value is false.</returns>
	[Category("CategoryContent")]
	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool IncludeContentFromStartingLocation
	{
		get
		{
			return includeContentFromStartingLocation;
		}
		set
		{
			includeContentFromStartingLocation = value;
		}
	}

	/// <summary>Gets or sets an enumeration value that specifies the sort order for the Web sites.</summary>
	/// <returns>The default value for this property is NavigationOrder.</returns>
	[Category("CategoryOrganization")]
	[DefaultValue(NavigationSortOption.NavigationOrder)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public NavigationSortOption SortWebsBy
	{
		get
		{
			return sortWebsBy;
		}
		set
		{
			sortWebsBy = value;
		}
	}

	/// <summary>Gets or sets an enumeration value that specifies the sort direction for the Web site sort order.</summary>
	[Category("CategoryOrganization")]
	[DefaultValue(SortDirection.Asc)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public SortDirection SortWebsByDirection
	{
		get
		{
			return sortWebsByDirection;
		}
		set
		{
			sortWebsByDirection = value;
		}
	}

	/// <summary>Gets or sets an enumeration value that determines the sort order for Web pages.</summary>
	[Category("CategoryOrganization")]
	[DefaultValue(NavigationSortOption.NavigationOrder)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public NavigationSortOption SortPagesBy
	{
		get
		{
			return sortPagesBy;
		}
		set
		{
			sortPagesBy = value;
		}
	}

	/// <summary>Gets or sets an enumeration value that determines a sort direction for the page sort order.</summary>
	[Category("CategoryOrganization")]
	[DefaultValue(SortDirection.Asc)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public SortDirection SortPagesByDirection
	{
		get
		{
			return sortPagesByDirection;
		}
		set
		{
			sortPagesByDirection = value;
		}
	}

	internal static SiteMapProvider GetNavProvider()
	{
		return SwitchableSiteMapProvider.GetUnderlyingProvider(SiteMap.Providers["CurrentNavigationSwitchableProvider"]);
	}

	/// <summary>Returns the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.TableOfContentsToolPart" /> object that are displayed in the toolbar.</summary>
	/// <returns>An array of ToolPart objects that appear in the toolbar.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		SiteMapProvider navProvider = GetNavProvider();
		ToolPart toolPart = ((!(navProvider is TaxonomySiteMapProvider) || SPContext.Current.Site.CompatibilityLevel == 14) ? ((BaseTableOfContentsToolPart)new TableOfContentsToolPart()) : ((BaseTableOfContentsToolPart)new TableOfContentsTaxonomyToolPart()));
		return new ToolPart[2]
		{
			toolPart,
			new WebPartToolPart()
		};
	}

	/// <summary>Creates a data source for the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.TableOfContentsWebPart" /> object.</summary>
	protected override LevelHierarchyDataSource CreateDataSource()
	{
		SiteMapProvider navProvider = GetNavProvider();
		if (navProvider is TaxonomySiteMapProvider provider)
		{
			return new TableOfContentsTaxonomyDataSource(provider);
		}
		return new TableOfContentsDataSource(navProvider as PortalSiteMapProvider);
	}

	/// <summary>Configures the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.TableOfContentsDataSource" /> object.</summary>
	/// <param name="levelHierarchyDataSource">A LevelHierarchyDataSource to configure.</param>
	protected override void ConfigureDataSource(LevelHierarchyDataSource levelHierarchyDataSource)
	{
		base.ConfigureDataSource(levelHierarchyDataSource);
		if (levelHierarchyDataSource is BaseTableOfContentsDataSource baseTableOfContentsDataSource)
		{
			baseTableOfContentsDataSource.AnchorWeb = AnchorLocation;
			baseTableOfContentsDataSource.IncludeContentFromStartingLocation = IncludeContentFromStartingLocation;
			if (levelHierarchyDataSource is TableOfContentsDataSource tableOfContentsDataSource)
			{
				tableOfContentsDataSource.ShowPages = ShowPages;
				tableOfContentsDataSource.SortWebsBy = SortWebsBy;
				tableOfContentsDataSource.SortWebsByDirection = SortWebsByDirection;
				tableOfContentsDataSource.SortPagesBy = SortPagesBy;
				tableOfContentsDataSource.SortPagesByDirection = SortPagesByDirection;
				tableOfContentsDataSource.IncludeHiddenPages = IncludeHiddenPages;
				tableOfContentsDataSource.IncludeHiddenWebs = IncludeHiddenWebs;
			}
			else if (levelHierarchyDataSource is TableOfContentsTaxonomyDataSource tableOfContentsTaxonomyDataSource)
			{
				tableOfContentsTaxonomyDataSource.StartFromCurrentNode = StartFromCurrentNode;
			}
		}
	}

	/// <summary>Sets the ASP.NET CreateChildControls method.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (!ensureAnchorLocation())
		{
			Literal literal = new Literal();
			string text = SPHttpUtility.HtmlEncode(AnchorLocation);
			string format = SPHttpUtility.HtmlEncode(Resources.GetString("TableOfContentsWebPartWebNotFoundError"));
			literal.Text = SPHttpUtility.NoEncode(string.Format(CultureInfo.InvariantCulture, format, new object[1] { text }));
			AddParsedSubObject(literal);
		}
		else
		{
			base.CreateChildControls();
		}
	}

	private static TableOfContentsWebPartErrorType CheckForKnownErrors(string anchorUrl)
	{
		SiteMapNode siteMapNode = null;
		try
		{
			siteMapNode = GetNavProvider().FindSiteMapNode(anchorUrl);
		}
		catch (NullReferenceException)
		{
			return TableOfContentsWebPartErrorType.FileNotFound;
		}
		catch (ArgumentException)
		{
			return TableOfContentsWebPartErrorType.FileNotFound;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(947288174u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "TOC webpart: unexpected exception thrown while trying to establish SiteMapNode.  anchorUrl: {0}, Exception Message: {1}, Stack Trace: {2}", anchorUrl, ex3.Message, ex3.StackTrace);
		}
		if (siteMapNode == null)
		{
			return TableOfContentsWebPartErrorType.FileNotFound;
		}
		return TableOfContentsWebPartErrorType.None;
	}

	private bool ensureAnchorLocation()
	{
		bool result = false;
		bool flag = false;
		try
		{
			if (string.IsNullOrEmpty(AnchorLocation) && SPContext.Current.Web != null)
			{
				AnchorLocation = SPContext.Current.Web.ServerRelativeUrl;
				flag = true;
			}
			if (CheckForKnownErrors(AnchorLocation) == TableOfContentsWebPartErrorType.None)
			{
				result = true;
			}
			else if (!string.IsNullOrEmpty(AnchorLocation) && AnchorLocation.StartsWith("/", StringComparison.Ordinal) && SPContext.Current.Site != null)
			{
				string text = AnchorLocation;
				string serverRelativeUrl = SPContext.Current.Site.ServerRelativeUrl;
				text = text.Insert(0, serverRelativeUrl);
				if (CheckForKnownErrors(text) == TableOfContentsWebPartErrorType.None)
				{
					AnchorLocation = text;
					flag = true;
					result = true;
				}
			}
			if (flag)
			{
				base.SaveProperties = true;
			}
		}
		catch (InvalidOperationException)
		{
		}
		catch (WebPartPageUserException)
		{
		}
		return result;
	}

	/// <summary>Updates any properties within a Web Part control that are dependent on the location of the page in the server hierarchy.</summary>
	/// <param name="ownerWeb">A <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> object.</param>
	void IWebPartVariationUpdate.Update(PublishingWeb ownerWeb)
	{
		string sourceUrl = AnchorLocation;
		AnchorLocation = ownerWeb.GetVariationUrlFromSourceUrl(sourceUrl);
	}

	/// <summary>Constructs a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.TableOfContentsWebPart" /> object.</summary>
	public TableOfContentsWebPart()
	{
	}
}
