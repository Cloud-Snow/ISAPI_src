using System;
using System.Collections;
using System.Reflection;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents an event that occurs within a document library. This class is maintained for backward-compatibility with event handling in Windows SharePoint Services 2.0.</summary>
[Obsolete("Use V3 style events")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPListEvent : IDisposable
{
	private ListEventParams m_params;

	private Hashtable m_htPropsBefore;

	private Hashtable m_htPropsAfter;

	private SPSite m_spsite;

	/// <summary>Gets the type of an event that occurs in a document library.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListEventType" /> value that indicates the type of event.</returns>
	public SPListEventType Type => (SPListEventType)m_params.eventType;

	/// <summary>Gets the GUID of the document library in which the event occurred.</summary>
	/// <returns>A GUID that specifies the list.</returns>
	public Guid ListID => m_params.guidList;

	/// <summary>Gets the title of the document library in which the event occurs.</summary>
	/// <returns>A string that contains the title of the document library.</returns>
	public string Title
	{
		get
		{
			if (m_params.bstrListTitle == null)
			{
				return string.Empty;
			}
			return m_params.bstrListTitle;
		}
	}

	/// <summary>Gets the display name of the user whose action triggers the event.</summary>
	/// <returns>A string that contains the name of the user.</returns>
	public string UserDisplayName
	{
		get
		{
			if (m_params.bstrUserDisplayName == null)
			{
				return string.Empty;
			}
			return m_params.bstrUserDisplayName;
		}
	}

	/// <summary>Gets the user name of the user whose action triggered the event.</summary>
	/// <returns>A string that contains the user name (DOMAIN\User_Alias) of the user.</returns>
	public string UserLoginName
	{
		get
		{
			if (m_params.bstrUserLoginName == null)
			{
				return string.Empty;
			}
			return m_params.bstrUserLoginName;
		}
	}

	/// <summary>Gets the ID of the user whose action triggered the event.</summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	public int UserID => m_params.iUserId;

	/// <summary>Gets the absolute URL of the site in which the event occurred.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string WebUrl
	{
		get
		{
			if (m_params.bstrWebUrl == null)
			{
				return string.Empty;
			}
			return m_params.bstrWebUrl;
		}
	}

	/// <summary>Gets the original site-relative URL of a document or folder before it was deleted, moved, or copied.</summary>
	/// <returns>A string that contains the original site-relative URL.</returns>
	public string UrlBefore
	{
		get
		{
			if (m_params.bstrUrlPre == null)
			{
				return string.Empty;
			}
			return m_params.bstrUrlPre;
		}
	}

	/// <summary>Gets the new site-relative URL of a document or folder after any event except deletion has occurred.</summary>
	/// <returns>A string that contains the new site-relative URL.</returns>
	public string UrlAfter
	{
		get
		{
			if (m_params.bstrUrlPost == null)
			{
				return string.Empty;
			}
			return m_params.bstrUrlPost;
		}
	}

	internal string SinkAssembly
	{
		get
		{
			if (m_params.bstrSinkAssembly == null)
			{
				return string.Empty;
			}
			return m_params.bstrSinkAssembly;
		}
	}

	internal string SinkClass
	{
		get
		{
			if (m_params.bstrSinkClass == null)
			{
				return string.Empty;
			}
			return m_params.bstrSinkClass;
		}
	}

	/// <summary>Gets an arbitrary string of properties used by an event handler for a document library.</summary>
	/// <returns>A string that contains the properties.</returns>
	public string SinkData
	{
		get
		{
			if (m_params.bstrSinkData == null)
			{
				return string.Empty;
			}
			return m_params.bstrSinkData;
		}
	}

	/// <summary>Gets a collection of key-value pairs that represent the state of a document in a document library before the document was modified.</summary>
	/// <returns>A Hashtable object that represents the state of the document before update.</returns>
	public Hashtable PropertiesBefore
	{
		get
		{
			if (m_htPropsBefore == null)
			{
				m_htPropsBefore = SPUtility.HashtableFromArray(m_params.varPropertiesPre);
			}
			return m_htPropsBefore;
		}
	}

	/// <summary>Gets a collection of key-value pairs that represent the state of a document in a document library after the document was modified.</summary>
	/// <returns>A Hashtable object that represents the state of the document after update.</returns>
	public Hashtable PropertiesAfter
	{
		get
		{
			if (m_htPropsAfter == null)
			{
				m_htPropsAfter = SPUtility.HashtableFromArray(m_params.varPropertiesPost);
			}
			return m_htPropsAfter;
		}
	}

	/// <summary>Gets the parent site of the list in which the event occurs.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the parent site.</returns>
	public SPSite Site
	{
		get
		{
			if (m_spsite == null)
			{
				m_spsite = new SPSite(WebUrl);
			}
			return m_spsite;
		}
	}

	internal static bool EventsEnabledThisThread
	{
		get
		{
			object obj = SPThreadContext.Items["EVENTS_ENABLED_THIS_THREAD"];
			if (obj != null)
			{
				return (bool)obj;
			}
			return true;
		}
		set
		{
			SPThreadContext.Items["EVENTS_ENABLED_THIS_THREAD"] = value;
		}
	}

	internal SPListEvent(ListEventParams p)
	{
		m_params = p;
		m_htPropsBefore = null;
		m_htPropsAfter = null;
		m_spsite = null;
	}

	/// <summary>This type or member supports Microsoft Windows SharePoint Services and is not intended to be used directly from your code.</summary>
	public static IListEventSink LoadHandler(string strAssembly, string strClass, string strUrl, string strTitle, out string strFailureMessage)
	{
		Assembly assembly = null;
		Type type = null;
		IListEventSink result = null;
		string name = "ListEventFailLoadAssembly";
		strFailureMessage = null;
		try
		{
			assembly = Assembly.Load(strAssembly);
			name = "ListEventGetTypeFailed";
			type = assembly.GetType(strClass, throwOnError: true, ignoreCase: false);
			name = "ListEventFailCreateInstance";
			object obj = Activator.CreateInstance(type);
			name = "ListEventFailIListEventSink";
			result = (IListEventSink)obj;
		}
		catch (Exception ex)
		{
			strFailureMessage = SPResource.GetString(name, strAssembly, strClass, strUrl, strTitle) + " " + ex.Message;
		}
		return result;
	}

	internal static void HandleEvent(object oHandler)
	{
		if (!(oHandler is ListEventParams))
		{
			return;
		}
		WindowsIdentity windowsIdentity = null;
		bool flag = false;
		IListEventSink listEventSink = null;
		string strFailureMessage = null;
		string text = null;
		SPListEvent sPListEvent = new SPListEvent((ListEventParams)oHandler);
		string sinkAssembly = sPListEvent.SinkAssembly;
		string sinkClass = sPListEvent.SinkClass;
		string title = sPListEvent.Title;
		string text2 = ((string.Empty == sPListEvent.UrlAfter) ? sPListEvent.UrlBefore : sPListEvent.UrlAfter);
		try
		{
			DebugWriteLine("Handling event for " + sPListEvent.UrlAfter + ", user " + sPListEvent.UserDisplayName);
			listEventSink = LoadHandler(sinkAssembly, sinkClass, text2, title, out strFailureMessage);
			if (listEventSink != null)
			{
				flag = EventsEnabledThisThread;
				EventsEnabledThisThread = false;
				windowsIdentity = WindowsIdentity.GetCurrent();
				UnsafeNativeMethods.RevertToSelf();
				listEventSink.OnEvent(sPListEvent);
			}
		}
		catch (Exception ex)
		{
			text = ex.Message;
		}
		if (flag)
		{
			EventsEnabledThisThread = true;
		}
		windowsIdentity?.Impersonate();
		if (text != null)
		{
			strFailureMessage = SPResource.GetString("ListEventFailed", sinkAssembly, sinkClass, text2, title) + " " + text;
		}
		if (listEventSink != null && listEventSink is IDisposable)
		{
			try
			{
				((IDisposable)listEventSink).Dispose();
			}
			catch
			{
				DebugWriteLine("Sink's IDisposable::Dispose() threw an exception;");
			}
		}
		if (strFailureMessage != null)
		{
			ULSEvent.eventWSSEventManagerError.Send(strFailureMessage);
		}
		try
		{
			sPListEvent.Dispose();
			SPRequestManager.ForceDisposal();
		}
		catch
		{
			DebugWriteLine("Dispose of data for SPListEvent threw an exception;");
		}
	}

	/// <summary>Releases all unmanaged resources used by the list event.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		if (m_spsite != null)
		{
			m_spsite.Dispose();
			m_spsite = null;
		}
	}

	private static void DebugWriteLine(string message)
	{
		try
		{
			using (SecurityContext.RevertToSelf())
			{
			}
		}
		catch (Exception)
		{
			throw;
		}
	}
}
