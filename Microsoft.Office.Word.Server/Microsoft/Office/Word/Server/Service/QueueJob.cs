using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.ConversionServices;
using Microsoft.Office.ConversionServices.Service;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>Represents the timer job used to process items in the queue.</summary>
[Guid("60643D7E-D9AF-4E8A-BADB-97B3F7F70755")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class QueueJob : Microsoft.Office.ConversionServices.Service.QueueJob
{
	private WordServiceApplication m_serviceApp;

	private WordServiceApplicationProxy m_serviceAppProxy;

	/// <summary>Gets a value specifying the name of the timer job.</summary>
	/// <value>A string specifying the name of the timer job, in the current display language.</value>
	public override string DisplayName => ResourceHelper.GetString(LocStringId.QueueJobTitle);

	/// <summary>Gets a value specifying the object's type name.</summary>
	/// <value>A string specifying the type name for the object, used in Central Administration to show the object's type.</value>
	public override string TypeName => ResourceHelper.GetString(LocStringId.QueueJobTypeName);

	protected override ConversionServiceApplication ServiceApp => m_serviceApp;

	protected override ConversionServiceApplicationProxy ServiceAppProxy => m_serviceAppProxy;

	/// <summary>For internal use only.</summary>
	public QueueJob()
	{
	}

	internal QueueJob(string name, SPService service)
		: base(name, service)
	{
	}

	protected override bool EnsureServiceAppProxy()
	{
		m_serviceAppProxy = m_serviceApp.FindProxy(throwIfNotFound: true);
		Log.TraceTag(1832024171u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Using {1:T}", this, m_serviceAppProxy);
		if (m_serviceAppProxy.Status != SPObjectStatus.Online)
		{
			Log.TraceTag(1832024172u, Log.Category.TimerJob, Log.Level.Warning, "{0:T}: Canceling execution because {1:T} is not online (Status={2})", this, m_serviceAppProxy, m_serviceAppProxy.Status);
			return false;
		}
		return true;
	}

	protected override bool EnsureServiceApp()
	{
		m_serviceApp = ((WordService)base.Service).FindApplication((WordServiceApplication app) => app.QueueJob == this, throwIfNotFound: true);
		Log.TraceTag(1832024173u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Using {1:T}", this, m_serviceApp);
		if (m_serviceApp.Status != SPObjectStatus.Online)
		{
			Log.TraceTag(1832024174u, Log.Category.TimerJob, Log.Level.Warning, "{0:T}: Canceling execution because {1:T} is not online (Status={2})", this, m_serviceApp, m_serviceApp.Status);
			return false;
		}
		return true;
	}
}
