using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.ConversionServices;
using Microsoft.Office.ConversionServices.Local;
using Microsoft.Office.ConversionServices.Service;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>Represents an instance of the Word Automation Services service application.</summary>
[Guid("45D32CBC-1B8E-41B1-9A3B-FD709324A615")]
[ServiceBehavior(Namespace = "http://schemas.microsoft.com/office/server/word/2009/08/service")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[WordServiceApplicationBackup]
public sealed class WordServiceApplication : ConversionServiceApplication
{
	[Persisted]
	private QueueDatabase m_database;

	[Persisted]
	private WordServiceFormats m_enabledFormats;

	[Persisted]
	private bool m_disableEmbeddedFonts;

	[Persisted]
	private bool m_disableBinaryFileScan;

	[Persisted]
	private bool m_useFontEmbeddingSettingsForFixedFormats;

	[Persisted]
	private bool m_disableSandbox;

	/// <summary>Gets or sets the database used by the service application.</summary>
	public override QueueDatabase Database
	{
		get
		{
			return m_database;
		}
		internal set
		{
			m_database = value;
		}
	}

	/// <summary>Gets or sets the enabled/disabled state for each file format supported by the service application.</summary>
	public WordServiceFormats WordServiceFormats
	{
		get
		{
			return m_enabledFormats;
		}
		internal set
		{
			m_enabledFormats = value;
		}
	}

	/// <summary>Gets or sets the number of conversions assigned to a conversion process each time the timer job executes.</summary>
	public new int ConversionsPerInstance
	{
		get
		{
			return base.ConversionsPerInstance;
		}
		set
		{
			base.ConversionsPerInstance = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the maximum length of time that a conversion can execute before it is aborted.</summary>
	public new TimeSpan ConversionTimeout
	{
		get
		{
			return base.ConversionTimeout;
		}
		set
		{
			base.ConversionTimeout = value;
		}
	}

	/// <summary>Gets a value that indicates the frequency with which documents in the queue are dispatched for conversion.</summary>
	public new TimeSpan TimerJobFrequency => base.TimerJobFrequency;

	/// <summary>Gets or sets a value that indicates the maximum length of time that the conversion can be non-responsive before it is aborted.</summary>
	public new TimeSpan KeepAliveTimeout
	{
		get
		{
			return base.KeepAliveTimeout;
		}
		set
		{
			base.KeepAliveTimeout = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the length of time that a conversion can can execute before it is aborted.</summary>
	public new TimeSpan MaximumConversionTime
	{
		get
		{
			return base.MaximumConversionTime;
		}
		set
		{
			base.MaximumConversionTime = value;
		}
	}

	public new int MaximumSyncConversionRequests
	{
		get
		{
			return base.MaximumSyncConversionRequests;
		}
		set
		{
			base.MaximumSyncConversionRequests = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the maximum number of times a conversion will be restarted upon failure before it is marked <c>Failed</c>.</summary>
	public new int MaximumConversionAttempts
	{
		get
		{
			return base.MaximumConversionAttempts;
		}
		set
		{
			base.MaximumConversionAttempts = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if font embedding can be performed. If this setting is <c>true</c>, the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings.EmbedFonts" /> property has no effect.</summary>
	public bool DisableEmbeddedFonts
	{
		get
		{
			return m_disableEmbeddedFonts;
		}
		set
		{
			m_disableEmbeddedFonts = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether binary documents loaded by the service are subject to additional security validation.</summary>
	public bool DisableBinaryFileScan
	{
		get
		{
			return m_disableBinaryFileScan;
		}
		set
		{
			m_disableBinaryFileScan = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the maximum percentage of memory that can be consumed by the service application.</summary>
	public new int MaximumMemoryUsage
	{
		get
		{
			return base.MaximumMemoryUsage;
		}
		set
		{
			base.MaximumMemoryUsage = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the number of Word documents converted before the conversion process is recycled.</summary>
	public new int RecycleProcessThreshold
	{
		get
		{
			return base.RecycleProcessThreshold;
		}
		set
		{
			base.RecycleProcessThreshold = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the number of conversion processes running per server running the service application.</summary>
	public new int TotalActiveProcesses
	{
		get
		{
			return base.TotalActiveProcesses;
		}
		set
		{
			base.TotalActiveProcesses = value;
		}
	}

	public new int GoldenRatio
	{
		get
		{
			return base.GoldenRatio;
		}
		set
		{
			base.GoldenRatio = value;
		}
	}

	public new TimeSpan BatchWorkerTimeout
	{
		get
		{
			return base.BatchWorkerTimeout;
		}
		set
		{
			base.BatchWorkerTimeout = value;
		}
	}

	public new int JobExpirationDays
	{
		get
		{
			return base.JobExpirationDays;
		}
		set
		{
			base.JobExpirationDays = value;
		}
	}

	public bool UseFontEmbeddingSettingsForFixedFormats
	{
		get
		{
			return m_useFontEmbeddingSettingsForFixedFormats;
		}
		set
		{
			m_useFontEmbeddingSettingsForFixedFormats = value;
		}
	}

	public bool DisableSandbox
	{
		get
		{
			return m_disableSandbox;
		}
		set
		{
			m_disableSandbox = value;
		}
	}

	/// <summary>Gets a value specifying the object's type name.</summary>
	/// <value>A string specifying the type name for the object, used in Central Administration to show the object's type.</value>
	public override string TypeName => ResourceHelper.GetString(LocStringId.ServiceAppTypeName);

	/// <summary>Gets the class ID of the service application.</summary>
	public override Guid ApplicationClassId => new Guid("A6F8A2FD-E074-4D54-A5AB-70CD9791B22D");

	/// <summary>Gets the version of the service application.</summary>
	public override Version ApplicationVersion => new Version("1.0.0.0");

	/// <summary>Gets the URL for the administrative UI used to manage the service application.</summary>
	public override SPAdministrationLink ManageLink => Helper.GetManageLink(base.Id);

	/// <summary>Gets the URL for the properties UI used to manage the service application.</summary>
	public override SPAdministrationLink PropertiesLink => Helper.GetPropertiesLink(base.Id);

	/// <summary>Gets a value indicating whether the service application is shared across multiple SharePoint farms.</summary>
	/// <remarks>This value is always <c>false</c>.</remarks>
	public override bool Shared
	{
		get
		{
			return false;
		}
		set
		{
			throw new NotImplementedException();
		}
	}

	/// <summary>For internal use only.</summary>
	public WordServiceApplication()
	{
	}

	internal WordServiceApplication(string name, WordService service, QueueDatabase database, QueueJob queueJob, SPIisWebServiceApplicationPool appPool)
		: base(name, service, queueJob, appPool)
	{
		m_database = database;
		m_enabledFormats = new WordServiceFormats();
		m_disableEmbeddedFonts = false;
		m_disableBinaryFileScan = false;
	}

	/// <summary>Provisions the service application.</summary>
	public override void Provision()
	{
		ThrowIfNotValid(checkOnline: false);
		Log.TraceTag(1832024175u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Begin provisioning", this);
		base.Provision();
		((WordService)base.Service).RegisterHealthRules();
		Log.TraceTag(1832024176u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: End pnprovisioning ", this);
	}

	/// <summary>Unprovisions the service application.</summary>
	/// <param name="deleteData"><c>True</c> to delete any user data associated with the service application. Otherwise, user data is not deleted.</param>
	public override void Unprovision(bool deleteData)
	{
		ThrowIfNotValid(checkOnline: false);
		Log.TraceTag(1832024177u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Begin unprovisioning", this);
		base.Unprovision(deleteData);
		((WordService)base.Service).UnregisterHealthRules();
		Log.TraceTag(1832024178u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: End unprovisioning", this);
	}

	/// <summary>Deletes the service application.</summary>
	public override void Delete()
	{
		ThrowIfNotValid(checkOnline: false);
		WordServiceApplicationProxy wordServiceApplicationProxy = FindProxy(throwIfNotFound: false);
		if (wordServiceApplicationProxy != null)
		{
			Log.TraceTag(1832024179u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Deleting the {1} ", this, "Proxy");
			wordServiceApplicationProxy.Delete();
		}
		base.Delete();
	}

	internal WordServiceApplicationProxy FindProxy(bool throwIfNotFound)
	{
		ThrowIfNotValid(checkOnline: false);
		Log.TraceTag(1832024180u, Log.Category.ServiceInit, Log.Level.Verbose, "{0:T}: Finding the {1}", this, "Proxy");
		WordServiceProxy wordServiceProxy = WordServiceProxy.FindServiceProxy(base.Farm, throwIfNotFound);
		if (wordServiceProxy == null)
		{
			return null;
		}
		return wordServiceProxy.FindProxy(base.Name, throwIfNotFound);
	}

	internal override void AddWorkerSettings(LocalConversionItem convertRequest)
	{
		convertRequest.AddWorkerSetting("wordEnabledFormats", WordServiceFormats.ToExtensions());
		convertRequest.AddWorkerSetting("wordBlockFilesBeforeVersion", 0);
		convertRequest.AddWorkerSetting("wordDisableEmbeddedFonts", DisableEmbeddedFonts);
		convertRequest.AddWorkerSetting("Dpi", 576);
		convertRequest.AddWorkerSetting("DisableBinaryFileScan", DisableBinaryFileScan);
		convertRequest.AddWorkerSetting("wordFixedFormatUseFontEmbedSettings", UseFontEmbeddingSettingsForFixedFormats);
	}

	internal override void ReportCompletedConversion(LocalConversionItem convertRequest, Result? errorCode)
	{
		Log.SqmDataPointSafely1(SQM.AddTo1WideStream, SQMDP.DATAID_WORDSERVICESRETURNCODES, (uint)(errorCode ?? Result.NotFailed));
	}
}
