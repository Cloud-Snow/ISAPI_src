using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Abstract base class from which the <see cref="T:Microsoft.SharePoint.Deployment.SPExport" /> and <see cref="T:Microsoft.SharePoint.Deployment.SPImport" /> classes inherit.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPDeployment : IDisposable
{
	private const int ProgressEventObjectCount = 20;

	private DataFileManager m_dataFileManager;

	internal ObjectManager m_objectManager;

	internal SPDeploymentSchemaVersion m_schemaVersion;

	private int m_objectsTotal = -1;

	private int m_objectsProcessed;

	private int m_lastProgressEventObjectCount;

	private bool m_isDisposed;

	internal SPSite m_site;

	private bool m_Canceled;

	internal bool OperationCanceled => m_Canceled;

	internal string ConnectionString
	{
		get
		{
			SafeSqlConnectionStringBuilder connectionString = Site.ContentDatabase.ConnectionString;
			connectionString.ApplicationName = "Microsoft.SharePoint.Deployment";
			return connectionString.ToString();
		}
	}

	internal virtual string Name => null;

	/// <summary>Gets or sets a protected instance of an <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.SPSite" /> object instance.</returns>
	protected SPSite Site
	{
		get
		{
			return m_site;
		}
		set
		{
			m_site = value;
		}
	}

	internal DataFileManager DataFileManager
	{
		get
		{
			return m_dataFileManager;
		}
		set
		{
			m_dataFileManager = value;
		}
	}

	internal int ObjectsTotal
	{
		get
		{
			return m_objectsTotal;
		}
		set
		{
			m_objectsTotal = value;
		}
	}

	internal int ObjectsProcessed
	{
		get
		{
			return m_objectsProcessed;
		}
		set
		{
			m_objectsProcessed = value;
			if (m_objectsProcessed - m_lastProgressEventObjectCount >= 20)
			{
				OnProgressUpdated();
				m_lastProgressEventObjectCount = m_objectsProcessed;
			}
		}
	}

	/// <summary>Event that is raised when the deployment operation is started.</summary>
	public event EventHandler<SPDeploymentEventArgs> Started;

	/// <summary>Event that is raised when the deployment operation is completed.</summary>
	public event EventHandler<SPDeploymentEventArgs> Completed;

	/// <summary>Event that is raised when the deployment operation is cancelled.</summary>
	public event EventHandler<SPDeploymentEventArgs> Canceled;

	/// <summary>Event that is raised when the deployment operation recalculates the current progress of the deployment operation.</summary>
	public event EventHandler<SPDeploymentEventArgs> ProgressUpdated;

	/// <summary>Event that is raised when the deployment operation encounters an error or a warning.</summary>
	public event EventHandler<SPDeploymentErrorEventArgs> Error;

	/// <summary>Creates a new protected instance of the SPDeployment class.</summary>
	protected SPDeployment()
	{
		m_schemaVersion = new SPDeploymentSchemaVersion();
	}

	/// <summary>Starts the deployment operation.</summary>
	public abstract void Run();

	/// <summary>Cancels the deployment operation</summary>
	public virtual void Cancel()
	{
		m_Canceled = true;
	}

	/// <summary>Releases managed resources upon completing or cancelling the deployment operation.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		if (!m_isDisposed)
		{
			Dispose(disposing: true);
			GC.SuppressFinalize(this);
		}
	}

	protected virtual void Dispose(bool disposing)
	{
		m_isDisposed = true;
		if (m_site != null)
		{
			m_site.Dispose();
			m_site = null;
		}
	}

	internal void CheckCancel()
	{
		if (OperationCanceled)
		{
			OnCanceled();
			throw new SPException(SPResource.GetString("CanceledImportExport"));
		}
	}

	/// <summary>Raises the <see cref="E:Microsoft.SharePoint.Deployment.SPDeployment.Started event" />.</summary>
	protected virtual void OnStarted()
	{
		SPDeploymentEventArgs e = new SPDeploymentEventArgs(SPDeploymentStatus.Started, ObjectsProcessed, ObjectsTotal, DataFileManager.DataFilePath);
		OnStarted(e);
	}

	/// <summary>Raises the <see cref="E:Microsoft.SharePoint.Deployment.SPDeployment.Started" /> event.</summary>
	/// <param name="e">The <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentErrorEventArgs" /> value.</param>
	protected virtual void OnStarted(SPDeploymentEventArgs e)
	{
		if (this.Started != null)
		{
			this.Started(this, e);
		}
	}

	/// <summary>Raises the <see cref="E:Microsoft.SharePoint.Deployment.SPDeployment.Completed" /> event.</summary>
	protected virtual void OnCompleted()
	{
		if (this.Completed != null)
		{
			SPDeploymentEventArgs e = new SPDeploymentEventArgs(SPDeploymentStatus.Completed, ObjectsProcessed, ObjectsTotal, (DataFileManager != null) ? DataFileManager.DataFilePath : null);
			this.Completed(this, e);
		}
	}

	/// <summary>Raises the <see cref="E:Microsoft.SharePoint.Deployment.SPDeployment.Canceled" /> event.</summary>
	protected virtual void OnCanceled()
	{
		if (this.Canceled != null)
		{
			SPDeploymentEventArgs e = new SPDeploymentEventArgs(SPDeploymentStatus.Canceled, ObjectsProcessed, ObjectsTotal, DataFileManager.DataFilePath);
			this.Canceled(this, e);
		}
	}

	/// <summary>Raises the <see cref="E:Microsoft.SharePoint.Deployment.SPDeployment.ProgressUpdated event" />.</summary>
	protected virtual void OnProgressUpdated()
	{
		if (this.ProgressUpdated != null)
		{
			SPDeploymentEventArgs e = new SPDeploymentEventArgs(SPDeploymentStatus.InProgress, ObjectsProcessed, ObjectsTotal, DataFileManager.DataFilePath);
			this.ProgressUpdated(this, e);
		}
	}

	internal virtual void OnError(SPDeploymentErrorEventArgs e)
	{
		if (this.Error != null)
		{
			this.Error(this, e);
		}
	}

	internal virtual void RefreshSite(SPSite site)
	{
		m_site = site;
	}

	internal static string FormatTimeSpan(TimeSpan span)
	{
		if (span.Days > 0)
		{
			return span.Days.ToString("00", CultureInfo.InvariantCulture) + "." + span.Hours.ToString("00", CultureInfo.InvariantCulture) + ":" + span.Minutes.ToString("00", CultureInfo.InvariantCulture) + ":" + span.Seconds.ToString("00", CultureInfo.InvariantCulture);
		}
		return span.Hours.ToString("00", CultureInfo.InvariantCulture) + ":" + span.Minutes.ToString("00", CultureInfo.InvariantCulture) + ":" + span.Seconds.ToString("00", CultureInfo.InvariantCulture);
	}

	internal void Audit(bool start)
	{
		StringBuilder stringBuilder = new StringBuilder();
		try
		{
			stringBuilder.Append("<");
			if (string.IsNullOrEmpty(Name))
			{
				stringBuilder.Append("Deployment");
			}
			else
			{
				stringBuilder.Append(Name);
			}
			stringBuilder.Append(">");
			stringBuilder.AppendFormat("<RequestedBy>{0}</RequestedBy>", SPBackupRestore.GetRequestedBy());
			if (start)
			{
				stringBuilder.Append("<Start />");
			}
			else
			{
				stringBuilder.Append("<Completed />");
				stringBuilder.AppendFormat("<TotalItems>{0}</TotalItems>", ObjectsTotal);
			}
			stringBuilder.Append("</");
			if (string.IsNullOrEmpty(Name))
			{
				stringBuilder.Append("Deployment");
			}
			else
			{
				stringBuilder.Append(Name);
			}
			stringBuilder.Append(">");
			if (!Site.ReadOnly)
			{
				Site.Audit.WriteAuditEvent(SPAuditEventType.Custom, null, stringBuilder.ToString());
			}
			else
			{
				ULS.SendTraceTag(1702322740u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, stringBuilder.ToString());
			}
		}
		catch
		{
			ULS.SendTraceTag(947352426u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, "Error in writing " + stringBuilder.ToString() + " to the audit event log.");
		}
	}
}
