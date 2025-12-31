using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the the capabilities of Administration data source controls.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class AdministrationDataSourceView : DataSourceView, IStateManager
{
	private bool m_tracking;

	private StateBag m_viewState;

	private ParameterCollection m_selectParameters;

	private HttpContext m_context;

	private DataSourceControl m_owner;

	/// <summary>Gets the context of the AdministrationDataSourceView object.</summary>
	/// <returns>A System.Web.HttpContext object.</returns>
	protected HttpContext Context => m_context;

	/// <summary>Gets the data source control that contains the AdministrationDataSourceView object.</summary>
	/// <returns>The data source control that contains the AdministrationDataSourceView object.</returns>
	protected DataSourceControl Owner => m_owner;

	/// <summary>Gets the AdministrationDataSourceView parameters for which state is being maintained.</summary>
	/// <returns>A System.Web.UI.WebControls.ParameterCollection object that represents the parameters being maintained.</returns>
	public ParameterCollection SelectParameters
	{
		get
		{
			if (m_selectParameters == null)
			{
				m_selectParameters = new ParameterCollection();
				m_selectParameters.ParametersChanged += SelectParametersChangedEventHandler;
				if (m_tracking)
				{
					((IStateManager)m_selectParameters).TrackViewState();
				}
			}
			return m_selectParameters;
		}
	}

	/// <summary>Gets an object representing the current state of the AdministrationDataSourceView object.</summary>
	/// <returns>A System.Web.UI.Statebag object representing the state of the AdministrationDataSourceView object.</returns>
	protected StateBag ViewState
	{
		get
		{
			if (m_viewState == null)
			{
				m_viewState = new StateBag();
				if (m_tracking)
				{
					((IStateManager)m_viewState).TrackViewState();
				}
			}
			return m_viewState;
		}
	}

	/// <summary>Gets a value that indicates if the AdministrationDataSourceView is configured to maintain state.</summary>
	/// <returns>true if the state will be maintained; otherwise, false.</returns>
	public bool IsTrackingViewState => m_tracking;

	/// <summary>Inherited from System.Web.UI.DataSourceView.</summary>
	public override bool CanSort => false;

	/// <summary>Inherited from System.Web.UI.DataSourceView.</summary>
	public override bool CanPage => false;

	/// <summary>Inherited from System.Web.UI.DataSourceView.</summary>
	public override bool CanRetrieveTotalRowCount => false;

	/// <summary>Inherited from System.Web.UI.DataSourceView.</summary>
	public override bool CanDelete => false;

	/// <summary>Inherited from System.Web.UI.DataSourceView.</summary>
	public override bool CanInsert => false;

	/// <summary>Inherited from System.Web.UI.DataSourceView.</summary>
	public override bool CanUpdate => false;

	/// <summary>Returns the total number of rows in the AdministrationDataSourceView object.</summary>
	/// <returns>A 32-bit signed integer that indicates the number of rows in the AdministrationDataSourceView object. Returns zero unless overridden in a derived class.</returns>
	protected virtual int TotalRowCount => 0;

	/// <summary>Initializes a new instance of the AdministrationDataSourceView class.</summary>
	/// <param name="owner">The data source control that the AdministrationDataSourceView is associated with.</param>
	/// <param name="viewName">A string that contains the name of the AdministrationDataSourceViewobject.</param>
	/// <param name="context">A System.Web.HttpContext object.</param>
	protected AdministrationDataSourceView(DataSourceControl owner, string viewName, HttpContext context)
		: base(owner, viewName)
	{
		m_owner = owner;
		m_context = context;
	}

	/// <summary>When implemented in a derived class, gives each page the chance to parse parameters.</summary>
	/// <param name="parameterValues">An IDictionary representing the parameters to be parsed.</param>
	protected virtual void ParseParameters(IDictionary parameterValues)
	{
	}

	/// <typeparam name="T"></typeparam>
	protected static T GetFarmObject<T>(IDictionary parameterValues, string parameterName) where T : SPPersistedObject
	{
		string g = (string)parameterValues[parameterName];
		try
		{
			return SPFarm.Local.GetObject(new Guid(g)) as T;
		}
		catch
		{
		}
		return null;
	}

	/// <summary>Retrieves an object’s GUID.</summary>
	/// <returns>The named object’s GUID.</returns>
	/// <param name="parameterValues">An IDictionary object that contains the name / GUID pairs of objects in the SPFarm.</param>
	/// <param name="parameterName">A string that contains the name of the target object.</param>
	protected static Guid GetIdAsGuid(IDictionary parameterValues, string parameterName)
	{
		string text = (string)parameterValues[parameterName];
		if (!string.IsNullOrEmpty(text))
		{
			return new Guid(text);
		}
		return Guid.Empty;
	}

	private void SelectParametersChangedEventHandler(object o, EventArgs e)
	{
		OnDataSourceViewChanged(EventArgs.Empty);
	}

	/// <summary>Gets a list of data from the underlying data storage.</summary>
	/// <returns>An IEnumerable list of data from the underlying data storage.</returns>
	/// <param name="arguments">A DataSourceSelectArguments object that is used to request operations on the data beyond basic data retrieval.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override IEnumerable ExecuteSelect(DataSourceSelectArguments arguments)
	{
		if (SelectParameters.Count > 0)
		{
			IDictionary values = SelectParameters.GetValues(Context, Owner);
			ParseParameters(values);
		}
		IEnumerable result = Select(arguments);
		if (CanRetrieveTotalRowCount && arguments.RetrieveTotalRowCount)
		{
			arguments.TotalRowCount = TotalRowCount;
		}
		return result;
	}

	/// <summary>Gets a list of data from the underlying data storage.</summary>
	/// <returns>An IEnumerable list of data from the underlying data storage.</returns>
	/// <param name="arguments">A DataSourceSelectArguments that is used to request operations on the data beyond basic data retrieval.</param>
	protected abstract IEnumerable Select(DataSourceSelectArguments arguments);

	/// <summary>Activates state tracking for the AdministrationDataSourceView object.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void TrackViewState()
	{
		m_tracking = true;
		if (m_viewState != null)
		{
			((IStateManager)m_viewState).TrackViewState();
		}
		if (m_selectParameters != null)
		{
			((IStateManager)m_selectParameters).TrackViewState();
		}
	}

	/// <summary>Loads a saved state.</summary>
	/// <param name="savedState">An object array representing a saved state.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void LoadViewState(object savedState)
	{
		if (savedState != null)
		{
			object[] array = (object[])savedState;
			if (array[0] != null)
			{
				((IStateManager)ViewState).LoadViewState(array[0]);
			}
			if (array[1] != null)
			{
				((IStateManager)SelectParameters).LoadViewState(array[1]);
			}
		}
	}

	/// <summary>Saves the state of the AdministrationDataSourceView object.</summary>
	/// <returns>An object array representing the state of the AdministrationDataSourceView object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public object SaveViewState()
	{
		object[] array = new object[2]
		{
			(m_viewState != null) ? ((IStateManager)m_viewState).SaveViewState() : null,
			(m_selectParameters != null) ? ((IStateManager)m_selectParameters).SaveViewState() : null
		};
		if (array[0] == null && array[1] == null)
		{
			return null;
		}
		return array;
	}
}
