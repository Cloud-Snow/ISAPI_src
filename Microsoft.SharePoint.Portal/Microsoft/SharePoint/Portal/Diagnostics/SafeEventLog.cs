using System;
using System.Diagnostics;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Diagnostics;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SafeEventLog
{
	private EventLog m_EventLog;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public EventLog EventLog
	{
		get
		{
			return m_EventLog;
		}
		set
		{
			m_EventLog = value;
		}
	}

	static SafeEventLog()
	{
		PortalLog.ShouldLog(PortalLogLevel.Critical);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SafeEventLog()
		: this(null)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="eventLog"></param>
	public SafeEventLog(EventLog eventLog)
	{
		m_EventLog = eventLog;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="description"></param>
	public void WriteEntry(string description)
	{
		WriteEntry(description, null, EventLogEntryType.Information, 0);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="description"></param>
	/// <param name="type"></param>
	public void WriteEntry(string description, EventLogEntryType type)
	{
		WriteEntry(description, null, type, 0);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="description"></param>
	/// <param name="type"></param>
	/// <param name="eventID"></param>
	public void WriteEntry(string description, EventLogEntryType type, int eventID)
	{
		WriteEntry(description, null, type, eventID);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	public void WriteEntry(Exception e)
	{
		WriteEntry(null, e, EventLogEntryType.Error, 0);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	/// <param name="eventID"></param>
	public void WriteEntry(Exception e, int eventID)
	{
		WriteEntry(null, e, EventLogEntryType.Error, eventID);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	/// <param name="type"></param>
	public void WriteEntry(Exception e, EventLogEntryType type)
	{
		WriteEntry(null, e, type, 0);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	/// <param name="type"></param>
	/// <param name="eventID"></param>
	public void WriteEntry(Exception e, EventLogEntryType type, int eventID)
	{
		WriteEntry(null, e, type, eventID);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="description"></param>
	/// <param name="e"></param>
	public void WriteEntry(string description, Exception e)
	{
		WriteEntry(description, e, EventLogEntryType.Error, 0);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="description"></param>
	/// <param name="e"></param>
	/// <param name="eventID"></param>
	public void WriteEntry(string description, Exception e, int eventID)
	{
		WriteEntry(description, e, EventLogEntryType.Error, eventID);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="message"></param>
	/// <param name="e"></param>
	/// <param name="type"></param>
	/// <param name="eventID"></param>
	public void WriteEntry(string message, Exception e, EventLogEntryType type, int eventID)
	{
		WriteEntry(m_EventLog, message, e, type, eventID, null);
	}

	internal static void WriteEntry(EventLog eventLog, string message, Exception e, EventLogEntryType type, int eventID, string data)
	{
		try
		{
			try
			{
				string text = ((data == null) ? null : "\r\n") + "AppDomain: " + AppDomain.CurrentDomain.FriendlyName;
				if (e != null)
				{
					if (message == null)
					{
						message = e.Message;
					}
					text += string.Format(CultureInfo.CurrentCulture, "\r\n{0}: {1}", new object[2]
					{
						e.GetType().FullName,
						e.ToString()
					});
				}
				data += text;
			}
			catch
			{
			}
			if (message == null)
			{
				return;
			}
			using (ServerApplication.BeginSecurityContext())
			{
				PortalLog.LogStringTag(925988452u, ULSCat.msoulscat_safeeventlog_cs, message, null);
				if (data != null)
				{
					PortalLog.LogStringTag(925988453u, ULSCat.msoulscat_safeeventlog_cs, data);
				}
				eventLog?.WriteEntry(message, type, eventID, 0, Encoding.Unicode.GetBytes(data));
			}
		}
		catch
		{
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="safeEventLog"></param>
	public static implicit operator EventLog(SafeEventLog safeEventLog)
	{
		return safeEventLog?.m_EventLog;
	}
}
