using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the calendar data source.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[NonVisualControl]
[ParseChildren(ChildrenAsProperties = true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPCalendarDataSource : Control, IDataSource
{
	private const string DefaultViewName = "";

	private static readonly object EventDataSourceChanged = new object();

	private static readonly object EventDataSourceChangedInternal = new object();

	private string m_currentViewGuid = "";

	private SPList m_currentList;

	private SPView m_currentView;

	private string m_selectedDate;

	private string m_viewType;

	private CalendarSourceView m_view;

	private string m_currentUrl;

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.SPList" /> value that represents the data source list.</summary>
	public SPList List
	{
		get
		{
			EnsureList();
			return m_currentList;
		}
		set
		{
			m_currentList = value;
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.SPView" /> value that represents the view.</summary>
	public SPView View
	{
		get
		{
			EnsureView();
			return m_currentView;
		}
		set
		{
			m_currentView = value;
		}
	}

	/// <summary>Gets or sets the string value that represents the selected date.</summary>
	public string SelectedDate
	{
		get
		{
			if (m_selectedDate == null)
			{
				EnsureView();
				m_selectedDate = SPUtility.GetSelectedDate(Context.Request, m_currentList.ParentWeb);
			}
			return m_selectedDate;
		}
		set
		{
			m_selectedDate = value;
		}
	}

	/// <summary>Gets or sets the string value that represents the view type.</summary>
	public string ViewType
	{
		get
		{
			if (m_viewType == null)
			{
				EnsureView();
				m_viewType = SPUtility.GetViewType(Context.Request);
			}
			return m_viewType;
		}
		set
		{
			m_viewType = value;
		}
	}

	/// <summary>Gets or sets the string value that represents the URL of the calendar data source.</summary>
	public string Url
	{
		get
		{
			if (m_currentUrl == null)
			{
				m_currentUrl = SPAlternateUrl.ContextUri.ToString();
			}
			return m_currentUrl;
		}
		set
		{
			if (SPUrlUtility.IsUrlRelative(value.ToString()))
			{
				m_currentUrl = value;
				return;
			}
			throw new ArgumentException(SPResource.GetString("UrlIsNotSafe"));
		}
	}

	internal event EventHandler DataSourceChangedInternal
	{
		add
		{
			base.Events.AddHandler(EventDataSourceChangedInternal, value);
		}
		remove
		{
			base.Events.RemoveHandler(EventDataSourceChangedInternal, value);
		}
	}

	event EventHandler IDataSource.DataSourceChanged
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.SPCalendarDataSource" /> class.</summary>
	public SPCalendarDataSource()
	{
	}

	private void EnsureList()
	{
		if (m_currentList != null)
		{
			return;
		}
		SPWeb contextWeb = SPControl.GetContextWeb(Context);
		try
		{
			try
			{
				if (!string.IsNullOrEmpty(m_currentUrl))
				{
					m_currentView = contextWeb.GetViewFromUrl(m_currentUrl);
				}
			}
			catch
			{
			}
			if (m_currentView == null)
			{
				m_currentView = contextWeb.GetViewFromUrl(SPAlternateUrl.ContextUri.ToString());
			}
			m_currentList = m_currentView.ParentList;
		}
		catch
		{
		}
	}

	private void EnsureView()
	{
		if (m_currentView != null)
		{
			return;
		}
		SPWeb contextWeb = SPControl.GetContextWeb(Context);
		try
		{
			m_currentView = contextWeb.GetViewFromUrl(SPAlternateUrl.ContextUri.ToString());
		}
		catch
		{
		}
	}

	private CalendarSourceView internalGetView(string viewName)
	{
		if (m_view == null)
		{
			m_view = new CalendarSourceView(this, (m_currentViewGuid == null) ? "" : viewName);
		}
		return m_view;
	}

	/// <summary>Returns the view name of the current object.</summary>
	/// <param name="viewName">View name</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected DataSourceView GetView(string viewName)
	{
		return internalGetView(viewName);
	}

	/// <summary>Returns the collection of view names.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected ICollection GetViewNames()
	{
		return new string[1] { internalGetView(null).Name };
	}

	private void OnDataSourceChanged(EventArgs e)
	{
		((EventHandler)base.Events[EventDataSourceChanged])?.Invoke(this, e);
	}

	private void OnDataSourceChangedInternal(EventArgs e)
	{
		((EventHandler)base.Events[EventDataSourceChangedInternal])?.Invoke(this, e);
	}

	/// <param name="e"></param>
	protected virtual void RaiseDataSourceChangedEvent(EventArgs e)
	{
		OnDataSourceChangedInternal(e);
		OnDataSourceChanged(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	DataSourceView IDataSource.GetView(string viewName)
	{
		return GetView(viewName);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	ICollection IDataSource.GetViewNames()
	{
		return GetViewNames();
	}
}
