using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Utilities;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class EventReceiverUtility
{
	public delegate void ItemEventReceiverCodeToRun(SPListItem item);

	public delegate void ItemEventReceiverCodeToRunProps(SPItemEventProperties properties);

	public delegate void ListEventReceiverCodeToRun(SPList list);

	public delegate void WebEventReceiverCodeToRun(SPWeb web);

	private class DisabledEventFiringScope : SPEventReceiverBase, IDisposable
	{
		private bool m_eventfiringenabled;

		private SPMonitoredScope m_scope;

		public DisabledEventFiringScope()
			: this(string.Empty)
		{
		}

		public DisabledEventFiringScope(string scopeName)
		{
			if (!string.IsNullOrEmpty(scopeName))
			{
				m_scope = new SPMonitoredScope(scopeName);
			}
			m_eventfiringenabled = base.EventFiringEnabled;
			if (m_eventfiringenabled)
			{
				base.EventFiringEnabled = false;
			}
		}

		public void Dispose()
		{
			if (m_eventfiringenabled)
			{
				base.EventFiringEnabled = true;
			}
			if (m_scope != null)
			{
				m_scope.Dispose();
				m_scope = null;
			}
		}
	}

	internal static IDisposable GetDisabledEventFiringScope(string scopeName)
	{
		return new DisabledEventFiringScope(scopeName);
	}

	internal static IDisposable GetDisabledEventFiringScope()
	{
		return new DisabledEventFiringScope();
	}

	public static bool RunAndHandleVersionConflicts(string eventReceiverName, SPItemEventProperties properties, ItemEventReceiverCodeToRun codeToRun)
	{
		return RunAndHandleVersionConflictsProps(eventReceiverName, properties, delegate(SPItemEventProperties props)
		{
			codeToRun(props.ListItem);
		});
	}

	public static bool RunAndHandleVersionConflictsProps(string eventReceiverName, SPItemEventProperties properties, ItemEventReceiverCodeToRunProps codeToRun)
	{
		return RunAndHandleVersionConflictsExProps(new MonitoredScopeWrapper(eventReceiverName), disableEventFiring: true, properties, codeToRun);
	}

	internal static bool RunAndHandleVersionConflictsEx(MonitoredScopeWrapper monitoredScopeWrapper, bool disableEventFiring, SPItemEventProperties properties, ItemEventReceiverCodeToRun codeToRun)
	{
		return RunAndHandleVersionConflictsExProps(monitoredScopeWrapper, disableEventFiring, properties, delegate(SPItemEventProperties props)
		{
			codeToRun(props.ListItem);
		});
	}

	internal static bool RunAndHandleVersionConflictsExProps(MonitoredScopeWrapper monitoredScopeWrapper, bool disableEventFiring, SPItemEventProperties properties, ItemEventReceiverCodeToRunProps codeToRun)
	{
		return RunItemEventReceiverExProps(handleVersionConflicts: true, monitoredScopeWrapper, disableEventFiring, properties, codeToRun);
	}

	public static bool RunItemEventReceiver(string eventReceiverName, SPItemEventProperties properties, ItemEventReceiverCodeToRun codeToRun)
	{
		return RunItemEventReceiverProps(eventReceiverName, properties, delegate(SPItemEventProperties props)
		{
			codeToRun(props.ListItem);
		});
	}

	public static bool RunItemEventReceiverProps(string eventReceiverName, SPItemEventProperties properties, ItemEventReceiverCodeToRunProps codeToRun)
	{
		return RunItemEventReceiverExProps(new MonitoredScopeWrapper(eventReceiverName), disableEventFiring: false, properties, codeToRun);
	}

	internal static bool RunItemEventReceiverEx(MonitoredScopeWrapper monitoredScopeWrapper, bool disableEventFiring, SPItemEventProperties properties, ItemEventReceiverCodeToRun codeToRun)
	{
		return RunItemEventReceiverExProps(monitoredScopeWrapper, disableEventFiring, properties, delegate(SPItemEventProperties props)
		{
			codeToRun(props.ListItem);
		});
	}

	internal static bool RunItemEventReceiverExProps(MonitoredScopeWrapper monitoredScopeWrapper, bool disableEventFiring, SPItemEventProperties properties, ItemEventReceiverCodeToRunProps codeToRun)
	{
		return RunItemEventReceiverExProps(handleVersionConflicts: false, monitoredScopeWrapper, disableEventFiring, properties, codeToRun);
	}

	private static bool RunItemEventReceiverEx(bool handleVersionConflicts, MonitoredScopeWrapper monitoredScopeWrapper, bool disableEventFiring, SPItemEventProperties properties, ItemEventReceiverCodeToRun codeToRun)
	{
		return RunItemEventReceiverExProps(handleVersionConflicts, monitoredScopeWrapper, disableEventFiring, properties, delegate(SPItemEventProperties props)
		{
			codeToRun(props.ListItem);
		});
	}

	private static bool RunItemEventReceiverExProps(bool handleVersionConflicts, MonitoredScopeWrapper monitoredScopeWrapper, bool disableEventFiring, SPItemEventProperties properties, ItemEventReceiverCodeToRunProps codeToRun)
	{
		if (monitoredScopeWrapper == null)
		{
			monitoredScopeWrapper = new MonitoredScopeWrapper("item event receiver");
		}
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (codeToRun == null)
		{
			throw new ArgumentNullException("codeToRun");
		}
		string scopeName = monitoredScopeWrapper.ScopeName;
		if (properties.ListItemId <= 0 || properties.ListId == Guid.Empty)
		{
			ULS.SendTraceTag(1630696555u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Skipping {0} because properties.ListItem == null. This may happen for new items, e.g. items w/missing required properties or w/required c/o. Generally ignoreable assuming appropriate this scenarios is covered by other events.", scopeName);
			return false;
		}
		using (disableEventFiring ? GetDisabledEventFiringScope() : null)
		{
			try
			{
				monitoredScopeWrapper.RunWithMonitoredScope(delegate
				{
					codeToRun(properties);
				});
			}
			catch (SPException ex)
			{
				if (!handleVersionConflicts || !IsVersionConflictException(ex))
				{
					ULS.SendTraceTag(1337311u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Unexpected, "Non-version conflict error in RunItemEventReceiverExProps.  Exception: {0}", ex.ToString());
					throw;
				}
				ULS.SendTraceTag(880372791u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Monitorable, "Version conflict occurred while calling Update() on an SPSite/SPWeb/SPList/SPListItem in RunAndHandleVersionConflicts for {1}.  There may be an event receiver registered which is creating new SPSite/SPWeb/SPList/SPListItem instances and calling Update() on the object(s) used in this event receiver.  This will have a significant impact on server performance if it happens consistently.  Exception: {0}", ex.ToString(), scopeName);
				properties.InvalidateWeb();
				monitoredScopeWrapper.RunWithMonitoredScope(delegate
				{
					codeToRun(properties);
				});
			}
		}
		return true;
	}

	public static void RunAndHandleVersionConflicts(SPListEventProperties properties, ListEventReceiverCodeToRun codeToRun)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (codeToRun == null)
		{
			throw new ArgumentNullException("codeToRun");
		}
		try
		{
			codeToRun(properties.List);
		}
		catch (SPException ex)
		{
			if (IsVersionConflictException(ex))
			{
				ULS.SendTraceTag(880372792u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Monitorable, "Version conflict occurred while calling Update() on an SPSite/SPWeb/SPList/SPListItem in RunAndHandleVersionConflicts.  There may be an event receiver registered which is creating new SPSite/SPWeb/SPList/SPListItem instances and calling Update() on the object(s) used in this event receiver.  This will have a significant impact on server performance if it happens consistently.  Exception: {0}", ex.ToString());
				properties.InvalidateWeb();
				codeToRun(properties.List);
				return;
			}
			ULS.SendTraceTag(1337312u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Unexpected, "Non-version conflict error in RunAndHandleVersionConflicts.  Exception: {0}", ex.ToString());
			throw;
		}
	}

	public static void RunAndHandleVersionConflicts(SPWebEventProperties properties, WebEventReceiverCodeToRun codeToRun)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (codeToRun == null)
		{
			throw new ArgumentNullException("codeToRun");
		}
		try
		{
			codeToRun(properties.Web);
		}
		catch (SPException ex)
		{
			if (IsVersionConflictException(ex))
			{
				ULS.SendTraceTag(880372793u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Monitorable, "Version conflict occurred while calling Update() on an SPSite/SPWeb/SPList/SPListItem in RunAndHandleVersionConflicts.  There may be an event receiver registered which is creating new SPSite/SPWeb/SPList/SPListItem instances and calling Update() on the object(s) used in this event receiver.  This will have a significant impact on server performance if it happens consistently.  Exception: {0}", ex.ToString());
				properties.InvalidateWeb();
				codeToRun(properties.Web);
				return;
			}
			ULS.SendTraceTag(1337313u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Unexpected, "Non-version conflict error in RunAndHandleVersionConflicts.  Exception: {0}", ex.ToString());
			throw;
		}
	}

	public static bool IsVersionConflictException(Exception e)
	{
		return SPUtility.IsSaveConflictException(e);
	}
}
