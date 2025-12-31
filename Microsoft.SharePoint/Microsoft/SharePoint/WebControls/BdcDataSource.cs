using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.WebControls;

/// <summary>A user control that facilitates data exchange between data source consumers, such as Web parts, and business data catalog data providers.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class BdcDataSource : DataSourceControl, INamingContainer, ISampleData
{
	private BdcDataSourceView _view;

	private bool connectionExplicitlyOpened;

	/// <summary>Sets or returns the path to the metadata file.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string MetadataFile
	{
		get
		{
			return GetView().MetadataFile;
		}
		set
		{
			GetView().MetadataFile = value;
		}
	}

	/// <summary>Sets or returns the name of the application from which to return the data.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string LobSystemInstanceName
	{
		get
		{
			return GetView().LobSystemInstanceName;
		}
		set
		{
			GetView().LobSystemInstanceName = value;
		}
	}

	/// <summary>Sets or returns the namespace of the entity for which to return data.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string EntityNamespace
	{
		get
		{
			return GetView().EntityNamespace;
		}
		set
		{
			GetView().EntityNamespace = value;
		}
	}

	/// <summary>Sets or returns the name of the entity for which to return data.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string EntityName
	{
		get
		{
			return GetView().EntityName;
		}
		set
		{
			GetView().EntityName = value;
		}
	}

	[DefaultValue(0)]
	public long EntityId
	{
		get
		{
			return GetView().EntityId;
		}
		set
		{
			GetView().EntityId = value;
		}
	}

	/// <summary>Sets or returns the name of the association for which to return the associated entity.</summary>
	/// <returns>Returns a <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string AssociationName
	{
		get
		{
			return GetView().AssociationName;
		}
		set
		{
			GetView().AssociationName = value;
		}
	}

	/// <summary>Sets or returns an array of entity IDs for the rows in the data source to use in the query.</summary>
	/// <returns>Returns an array of <see cref="T:System.Object" /> objects.</returns>
	[DefaultValue(null)]
	public object[] ItemIDs
	{
		get
		{
			return GetView().ItemIDs;
		}
		set
		{
			GetView().ItemIDs = value;
		}
	}

	/// <summary>Sets or returns the name of the specific finder of the items for which to return data.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string SpecificFinderName
	{
		get
		{
			return GetView().SpecificFinderName;
		}
		set
		{
			GetView().SpecificFinderName = value;
		}
	}

	/// <summary>Sets or returns the name of the finder of the items to return.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string FinderName
	{
		get
		{
			return GetView().FinderName;
		}
		set
		{
			GetView().FinderName = value;
		}
	}

	/// <summary>Sets or returns the number of rows for which to return data.</summary>
	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	[DefaultValue(0)]
	public int MaxRows
	{
		get
		{
			return GetView().MaxRows;
		}
		set
		{
			GetView().MaxRows = value;
		}
	}

	/// <summary>Sets or returns a value that represents the mode for whic returned data.</summary>
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.WebControls.BdcDataSourceMode" />.</returns>
	[DefaultValue(BdcDataSourceMode.List)]
	public BdcDataSourceMode Mode
	{
		get
		{
			return GetView().Mode;
		}
		set
		{
			GetView().Mode = value;
		}
	}

	/// <summary>Returns a collection of query parameters.</summary>
	/// <returns>Returns <see cref="T:System.Web.UI.WebControls.ParameterCollection" />.</returns>
	[DefaultValue(null)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public ParameterCollection SelectParameters => GetView().SelectParameters;

	/// <summary>Sets or returns a collection of filter parameters that the control uses to filter the returned data.</summary>
	/// <returns>Returns <see cref="T:System.Web.UI.WebControls.ParameterCollection" />.</returns>
	[DefaultValue(null)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public ParameterCollection FilterParameters => GetView().FilterParameters;

	/// <returns>Returns <see cref="T:System.Web.UI.WebControls.ParameterCollection" />.</returns>
	[DefaultValue(null)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public ParameterCollection SourceEntityParameters => GetView().SourceEntityParameters;

	/// <summary>Returns or sets the column names by which to sort the returned data and the sort order.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue(null)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public string Sort
	{
		get
		{
			return GetView().Sort;
		}
		set
		{
			GetView().Sort = value;
		}
	}

	/// <summary>Sets or returns a value that specifies whether the control accepts a query.</summary>
	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[DefaultValue(false)]
	public bool Enabled
	{
		get
		{
			return GetView().Enabled;
		}
		set
		{
			GetView().Enabled = value;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool ShowSampleData
	{
		get
		{
			return GetView().ShowSampleData;
		}
		set
		{
			GetView().ShowSampleData = value;
		}
	}

	/// <summary>Returns a value that represents whether data was returned from a query.</summary>
	/// <returns>Returns a <see cref="T:System.Boolean" />.</returns>
	public bool ReturnedAnyData => GetView().ReturnedAnyData;

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string SelectCommand
	{
		get
		{
			return GetView().SelectCommand;
		}
		set
		{
			GetView().SelectCommand = value;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string InsertCommand
	{
		get
		{
			return GetView().InsertCommand;
		}
		set
		{
			GetView().InsertCommand = value;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string UpdateCommand
	{
		get
		{
			return GetView().UpdateCommand;
		}
		set
		{
			GetView().UpdateCommand = value;
		}
	}

	/// <returns>Returns a <see cref="T:System.String" />.</returns>
	[DefaultValue("")]
	public string DeleteCommand
	{
		get
		{
			return GetView().DeleteCommand;
		}
		set
		{
			GetView().DeleteCommand = value;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPList" />.</returns>
	[DefaultValue(null)]
	public SPList List
	{
		get
		{
			return GetView().List;
		}
		set
		{
			GetView().List = value;
		}
	}

	/// <summary>Returns a collection that contains the parent entities in an association list.</summary>
	/// <returns>Returns <see cref="T:System.Collections.Generic.ICollection`1" />.</returns>
	public ICollection<IEntityInstance> ParentEntityInstances => GetView().ParentEntityInstances;

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.BdcDataSource" />.</summary>
	public BdcDataSource()
	{
	}

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.BdcDataSource" /> with a specified system and entity.</summary>
	/// <param name="mode">A <see cref="T:Microsoft.SharePoint.WebControls.BdcDataSourceMode" /> constant that specifies whether the control returns a single instance, a list of instances, or a list of associated instances. Corresponds to the value of the <see cref="P:Microsoft.SharePoint.WebControls.BdcDataSource.Mode" /> property.</param>
	/// <param name="metadataFile">A <see cref="System.String" /> that represents the path to the metadata file.</param>
	/// <param name="lobSystemInstanceName">A <see cref="T:System.String" /> that represents the name of the application from which to return the data. Corresponds to the value of the <see cref="P:Microsoft.SharePoint.WebControls.BdcDataSource.LobSystemInstanceName" /> property.</param>
	/// <param name="entityNamespace">A <see cref="T:System.String" /> that represents the namespace of the entity to return or, if the <paramref name="mode" /> parameter is set to <see cref="F:Microsoft.SharePoint.WebControls.BdcDataSourceMode.AssociationList" />, the namespace of the parent entity in the association. Corresponds to the value of the <see cref="P:Microsoft.SharePoint.WebControls.BdcDataSource.EntityNamespace" /> property.</param>
	/// <param name="entityName">A <see cref="T:System.String" /> that represents the name of the entity to return or, if the <paramref name="mode" /> parameter is set to <see cref="F:Microsoft.SharePoint.WebControls.BdcDataSourceMode.AssociationList" />, the name of the parent entity in the association. Corresponds to the value of the <see cref="P:Microsoft.SharePoint.WebControls.BdcDataSource.EntityName" /> property.</param>
	/// <param name="associationName">A <see cref="T:System.String" /> that represents the name of the association for which to return the associated entity. This parameter is ignored unless the <paramref name="mode" /> parameter is set to <see cref="F:Microsoft.SharePoint.WebControls.BdcDataSourceMode.AssociationList" />.  Corresponds to the value of the <see cref="P:Microsoft.SharePoint.WebControls.BdcDataSource.AssociationName" /> property.</param>
	/// <param name="itemIDs">An array of IDs of the entities to return.  If the <paramref name="mode" /> parameter is set to <see cref="F:Microsoft.SharePoint.WebControls.BdcDataSourceMode.Item" />, this parameter contains the ID for the item to return.  If the <paramref name="mode" /> parameter is set to <see cref="F:Microsoft.SharePoint.WebControls.BdcDataSourceMode.AssociationList" />, this parameter contains the ID of the first item in an associated list. This item is used to obtain the associated items in the list but is not returned; however, all associated items are returned. This parameter is ignored if the <paramref name="mode" /> parameter is set to <see cref="F:Microsoft.SharePoint.WebControls.BdcDataSourceMode.List" />.</param>
	public BdcDataSource(BdcDataSourceMode mode, string metadataFile, string lobSystemInstanceName, string entityNamespace, string entityName, string associationName, object[] itemIDs)
	{
		Mode = mode;
		MetadataFile = metadataFile;
		LobSystemInstanceName = lobSystemInstanceName;
		EntityNamespace = entityNamespace;
		EntityName = entityName;
		AssociationName = associationName;
		ItemIDs = itemIDs;
	}

	/// <param name="list"></param>
	/// <param name="strFinderName"></param>
	/// <param name="strViewXml"></param>
	public BdcDataSource(SPList list, string strFinderName, string strViewXml)
	{
		List = list;
		SPListDataSource dataSource = list.DataSource;
		MetadataFile = dataSource.GetProperty("Service");
		EntityName = dataSource.GetProperty("Entity");
		EntityNamespace = dataSource.GetProperty("EntityNamespace");
		SpecificFinderName = dataSource.GetProperty("SpecificFinder");
		LobSystemInstanceName = dataSource.GetProperty("LobSystemInstance");
		FinderName = strFinderName;
		SelectCommand = strViewXml;
		InsertCommand = strViewXml;
		UpdateCommand = strViewXml;
		DeleteCommand = strViewXml;
	}

	/// <summary>Opens a connection to the business data catalog data source.</summary>
	public void OpenConnection()
	{
		GetView().OpenConnection();
		connectionExplicitlyOpened = true;
	}

	/// <summary>Closes an open connection to the business data catalog data source.</summary>
	public void CloseConnection()
	{
		if (connectionExplicitlyOpened)
		{
			GetView().CloseConnection();
		}
	}

	/// <returns>Returns <see cref="T:System.Collections.IEnumerable" />.</returns>
	/// <param name="arguments"></param>
	public IEnumerable Select(DataSourceSelectArguments arguments)
	{
		return GetView().Select(arguments);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Page.LoadComplete += LoadCompleteEventHandler;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnUnload(EventArgs e)
	{
		CloseConnection();
		base.OnUnload(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override DataSourceView GetView(string viewName)
	{
		if (!string.IsNullOrEmpty(viewName))
		{
			bool flag = false;
			ICollection viewNames = GetViewNames();
			foreach (string item in viewNames)
			{
				if (item == viewName)
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				throw new ArgumentException(SPResource.GetString("BDCDataSourceViewNotValid"), "viewName");
			}
		}
		return GetView();
	}

	internal BdcDataSourceView GetView()
	{
		if (_view == null)
		{
			_view = new BdcDataSourceView(this, string.Empty, Context);
		}
		return _view;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override ICollection GetViewNames()
	{
		return Mode switch
		{
			BdcDataSourceMode.AssociationList => new string[1] { SpecificFinderName }, 
			BdcDataSourceMode.Item => new string[1] { SpecificFinderName }, 
			BdcDataSourceMode.List => new string[1] { FinderName }, 
			_ => throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BDCUnknownDataMode"), new object[1] { Mode })), 
		};
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void LoadViewState(object savedState)
	{
		Triplet triplet = (Triplet)savedState;
		if (savedState == null)
		{
			base.LoadViewState(null);
			return;
		}
		base.LoadViewState(triplet.First);
		if (triplet.Second != null)
		{
			((IStateManager)GetView()).LoadViewState(triplet.Second);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void TrackViewState()
	{
		base.TrackViewState();
		if (_view != null)
		{
			((IStateManager)_view).TrackViewState();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override object SaveViewState()
	{
		Triplet triplet = new Triplet();
		triplet.First = base.SaveViewState();
		if (_view != null)
		{
			triplet.Second = ((IStateManager)_view).SaveViewState();
		}
		if (triplet.First == null && triplet.Second == null)
		{
			return null;
		}
		return triplet;
	}

	private void LoadCompleteEventHandler(object sender, EventArgs e)
	{
		SelectParameters.UpdateValues(Context, this);
	}
}
