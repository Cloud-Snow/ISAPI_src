using System;
using System.Collections;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;
using Microsoft.Web.Design.Server;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a data source control used to access items in a list.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(ChildrenAsProperties = true)]
[PersistChildren(false)]
[ProxyDesigner("Microsoft.Web.Design.Remote.FpDataSourceProxyDesigner, Microsoft.Web.Design.Client, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPDataSource : DataSourceControl, ICloneable
{
	private SPDataSourceView _view;

	/// <summary>Represents the default view name. This is a constant.</summary>
	public static readonly string DefaultViewName = "DefaultView";

	/// <summary>Represents the system property prefix. This is a constant.</summary>
	public static readonly string SystemPropertyPrefix = "__sp";

	/// <summary>Specifies the mode of a SPDataSourceList. </summary>
	[DefaultValue("SPDataSourceMode.List")]
	public SPDataSourceMode DataSourceMode
	{
		get
		{
			return GetView().DataSourceMode;
		}
		set
		{
			GetView().DataSourceMode = value;
		}
	}

	/// <summary>Gets or sets the value representing select command.</summary>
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

	/// <summary>Gets the value representing the select parameters.</summary>
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public ParameterCollection SelectParameters => GetView().SelectParameters;

	/// <summary>Gets or sets the value representing the update command.</summary>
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

	/// <summary>Gets the value representing the update parameters.</summary>
	[DefaultValue(null)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public ParameterCollection UpdateParameters => GetView().UpdateParameters;

	/// <summary>Gets or sets the value representing insert command.</summary>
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

	/// <summary>Gets the value representing insert parameters.</summary>
	[DefaultValue(null)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public ParameterCollection InsertParameters => GetView().InsertParameters;

	/// <summary>Gets or sets the value representing delete command.</summary>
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

	/// <summary>Gets the value representing delete parameters.</summary>
	[DefaultValue(null)]
	[PersistenceMode(PersistenceMode.InnerProperty)]
	public ParameterCollection DeleteParameters => GetView().DeleteParameters;

	/// <summary>Gets or sets the Boolean value indicating that the internal name should be used.</summary>
	[DefaultValue(false)]
	public bool UseInternalName
	{
		get
		{
			return GetView().UseInternalName;
		}
		set
		{
			GetView().UseInternalName = value;
		}
	}

	[DefaultValue(false)]
	public bool UseServerDataFormat
	{
		get
		{
			return GetView().UseServerDataFormat;
		}
		set
		{
			GetView().UseServerDataFormat = value;
		}
	}

	/// <summary>Gets or sets the value representing the include hidden property.</summary>
	[DefaultValue(false)]
	public bool IncludeHidden
	{
		get
		{
			return GetView().IncludeHidden;
		}
		set
		{
			GetView().IncludeHidden = value;
		}
	}

	[DefaultValue(false)]
	public bool IncludeRootFolder
	{
		get
		{
			return GetView().IncludeRootFolder;
		}
		set
		{
			GetView().IncludeRootFolder = value;
		}
	}

	[DefaultValue(false)]
	public bool RecurrenceRowset
	{
		get
		{
			return GetView().RecurrenceRowset;
		}
		set
		{
			GetView().RecurrenceRowset = value;
		}
	}

	/// <summary>Gets or sets the value representing the scope.</summary>
	[DefaultValue(SPViewScope.Default)]
	public SPViewScope Scope
	{
		get
		{
			return GetView().Scope;
		}
		set
		{
			GetView().Scope = value;
		}
	}

	internal Guid ListGuid => GetView().ListGuid;

	internal int ListItemID => GetView().ListItemID;

	internal SPContext ItemContext
	{
		set
		{
			GetView().ItemContext = value;
		}
	}

	internal SPListItem ListItem => GetView().ListItem;

	internal int ListItemCount => GetView().ListItemCount;

	internal string WebURL => GetView().WebURL;

	internal SPWeb Web => GetView().Web;

	/// <summary>Gets or sets the value representing the list.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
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

	public event EventHandler Selecting;

	/// <summary>Initializes a new instance of a <see cref="T:Microsoft.SharePoint.WebControls.SPDataSource" /> class.</summary>
	public SPDataSource()
	{
	}

	public SPDataSource(SPList list)
	{
		List = list;
		UseInternalName = true;
		SelectCommand = "<View/>";
		DataFormParameter parameter = new DataFormParameter
		{
			Name = "ListID",
			ParameterKey = "ListID",
			PropertyName = "ParameterValues",
			DefaultValue = list.InternalName
		};
		SelectParameters.Add(parameter);
		InsertParameters.Add(parameter);
		UpdateParameters.Add(parameter);
		DeleteParameters.Add(parameter);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override ICollection GetViewNames()
	{
		ArrayList arrayList = new ArrayList(1);
		arrayList.Add(DefaultViewName);
		return arrayList;
	}

	/// <param name="viewName"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override DataSourceView GetView(string viewName)
	{
		if (viewName == null || (viewName.Length != 0 && viewName != DefaultViewName))
		{
			throw new ArgumentException();
		}
		return GetView();
	}

	public SPDataSourceView GetView()
	{
		if (_view == null)
		{
			_view = new SPDataSourceView(this, DefaultViewName);
		}
		return _view;
	}

	internal void ResetListItemID()
	{
		GetView().ResetListItemID();
	}

	internal static bool IsSystemPropertyName(string propertyName)
	{
		return propertyName?.StartsWith(SystemPropertyPrefix) ?? false;
	}

	/// <param name="arguments"></param>
	public virtual void OnSelecting(EventArgs arguments)
	{
		if (this.Selecting != null)
		{
			this.Selecting(this, arguments);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public object Clone()
	{
		SPDataSource sPDataSource = new SPDataSource();
		sPDataSource.DataSourceMode = DataSourceMode;
		sPDataSource.UseInternalName = UseInternalName;
		sPDataSource.UseServerDataFormat = UseServerDataFormat;
		sPDataSource.IncludeHidden = IncludeHidden;
		sPDataSource.Scope = Scope;
		sPDataSource.SelectCommand = SelectCommand;
		sPDataSource.UpdateCommand = UpdateCommand;
		sPDataSource.InsertCommand = InsertCommand;
		sPDataSource.DeleteCommand = DeleteCommand;
		foreach (Parameter selectParameter in SelectParameters)
		{
			sPDataSource.SelectParameters.Add(selectParameter);
		}
		foreach (Parameter updateParameter in UpdateParameters)
		{
			sPDataSource.UpdateParameters.Add(updateParameter);
		}
		foreach (Parameter insertParameter in InsertParameters)
		{
			sPDataSource.InsertParameters.Add(insertParameter);
		}
		foreach (Parameter deleteParameter in DeleteParameters)
		{
			sPDataSource.DeleteParameters.Add(deleteParameter);
		}
		return sPDataSource;
	}
}
