using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using Microsoft.Office.ConversionServices.Service;
using Microsoft.Office.Web.Common.RequestPipe;
using Microsoft.Office.Web.Common.Util;
using Microsoft.Office.Web.Conversion.Framework;
using Microsoft.Office.Word.Server.Conversions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.ConversionServices.Local;

[DataContract]
internal sealed class LocalConversionItem : ConversionSession, IFormattable
{
	private Ucid m_ucid;

	private byte[] m_userToken;

	private string m_inputFile;

	private string m_outputFile;

	private string m_inputWebUrl;

	private string m_outputWebUrl;

	private string m_inputTempFile;

	private string m_outputTempFile;

	private string m_tempDirectory;

	private ConversionJobSettings m_jobSettings;

	private Guid? m_partitionId;

	private bool m_syncJob;

	[DataMember]
	private WorkerSettings m_settings;

	public bool IsSyncJob
	{
		get
		{
			return m_syncJob;
		}
		set
		{
			m_syncJob = value;
		}
	}

	[DataMember]
	public Ucid Ucid
	{
		get
		{
			return m_ucid;
		}
		set
		{
			m_ucid = value;
		}
	}

	[DataMember]
	internal byte[] UserToken
	{
		get
		{
			return m_userToken;
		}
		set
		{
			m_userToken = value;
		}
	}

	[DataMember]
	internal string InputFile
	{
		get
		{
			return m_inputFile;
		}
		set
		{
			m_inputFile = value;
		}
	}

	[DataMember]
	internal string OutputFile
	{
		get
		{
			return m_outputFile;
		}
		set
		{
			m_outputFile = value;
		}
	}

	internal string InputWebUrl => m_inputWebUrl;

	internal string OutputWebUrl => m_outputWebUrl;

	[DataMember]
	internal string InputTempFile
	{
		get
		{
			return m_inputTempFile;
		}
		set
		{
			m_inputTempFile = value;
		}
	}

	[DataMember]
	internal string OutputTempFile
	{
		get
		{
			return m_outputTempFile;
		}
		set
		{
			m_outputTempFile = value;
		}
	}

	internal Stopwatch ConversionStopwatch { get; set; }

	internal int InputFileSize { get; set; }

	internal int MaxInputFileSize { get; set; }

	public override string LogId => m_ucid.ToString();

	public override string SubscriberId => Ucid.ToString();

	public override bool IsCompleted => false;

	public override bool IsUnique => true;

	public override RequestPriority Priority
	{
		get
		{
			if (!IsSyncJob)
			{
				return RequestPriority.Low;
			}
			return RequestPriority.Default;
		}
	}

	public override bool ShouldSendResponseAfterWorkerFinished => true;

	internal AppSettings GetWorkerSettings()
	{
		m_jobSettings.EnumerateSettings(m_outputTempFile, m_settings.AddSetting);
		return new AppSettings(m_settings);
	}

	internal LocalConversionItem(Ucid ucid, byte[] userToken, ConversionJobSettings jobSettings, Guid? partitionId, string inputFile, string outputFile, string inputWebUrl, string outputWebUrl, string inputTempFile, string outputTempFile)
		: base((Guid)ucid)
	{
		m_ucid = ucid;
		m_userToken = userToken;
		if (m_userToken != null && m_userToken.Length == 0)
		{
			m_userToken = null;
		}
		m_jobSettings = jobSettings;
		m_partitionId = partitionId;
		m_inputFile = inputFile;
		m_outputFile = outputFile;
		m_inputWebUrl = inputWebUrl;
		m_outputWebUrl = outputWebUrl;
		m_inputTempFile = inputTempFile;
		m_outputTempFile = outputTempFile;
		m_settings = new WorkerSettings();
		m_syncJob = false;
	}

	internal void AddWorkerSetting<T>(string name, T value) where T : IConvertible
	{
		Log.TraceTag(1832021605u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Worker setting {1}={2}", this, name, value);
		m_settings.AddSetting(name, value);
	}

	internal void DownloadInputFile()
	{
		Log.TraceTag(1832021606u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Begin download input file '{1}'. Opening site.", this, m_inputFile);
		using (SPSite sPSite = new SPSite(m_inputFile, new SPUserToken(m_userToken)))
		{
			Log.TraceTag(1832021607u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Opened site '{1}'. Opening web.", this, sPSite);
			using (SPWeb sPWeb = sPSite.OpenWeb())
			{
				Log.TraceTag(1832021608u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Opened web '{1}'. Opening file.", this, sPWeb);
				SPFile file = sPWeb.GetFile(m_inputFile);
				Log.TraceTag(1832021609u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: File '{1}' opened. Opening source file stream.", this, file);
				using (Stream srcStream = file.OpenBinaryStream())
				{
					Log.TraceTag(1832021610u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Opened source stream. Opening temp file '{1}'.", this, m_inputTempFile);
					using (FileStream destStream = File.OpenWrite(m_inputTempFile))
					{
						Log.TraceTag(1832021611u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Opened temp file. Copying stream.", this);
						InputFileSize = FileUtil.CopyStream(srcStream, destStream);
						Log.TraceTag(1832021612u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Copy complete. Closing temp file.", this);
					}
					Log.TraceTag(1832021613u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Closing source file & stream.", this);
				}
				Log.TraceTag(1832021614u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Closing web.", this);
			}
			Log.TraceTag(1832021615u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: Closing site.", this);
		}
		Log.TraceTag(1832021616u, Log.Category.TimerJob, Log.Level.Verbose, "{0:T}: End download input file.", this);
	}

	internal void UploadOutputFile()
	{
		Log.TraceTag(1832021617u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Begin upload output file '{1}'. Opening temp file '{2}'.", this, m_outputFile, m_outputTempFile);
		using (FileStream file = File.Open(m_outputTempFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
		{
			Log.TraceTag(1832021618u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Opened temp file. Opening site.", this);
			using (SPSite sPSite = new SPSite(m_outputFile, new SPUserToken(m_userToken)))
			{
				Log.TraceTag(1832021619u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Opened site '{1}'. Opening web.", this, sPSite);
				using (SPWeb sPWeb = sPSite.OpenWeb())
				{
					Log.TraceTag(1832021620u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Opened web '{1}'. Uploading file.", this, sPWeb);
					SPFile sPFile = sPWeb.Files.Add(m_outputFile, file, m_jobSettings.OutputSaveBehavior != SaveBehavior.NeverOverwrite);
					Log.TraceTag(1832021621u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Uploaded file '{1}'. Closing web.", this, sPFile);
				}
				Log.TraceTag(1832021622u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Closed web. Closing site.", this);
			}
			Log.TraceTag(1832021623u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Closed site. Closing temp file.", this);
		}
		Log.TraceTag(1832021624u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: End upload output file.", this);
	}

	public string ToString(string format, IFormatProvider formatProvider)
	{
		if (string.Equals(format, "T", StringComparison.Ordinal))
		{
			return string.Format(formatProvider, "Item {0}", new object[1] { Ucid });
		}
		return ToString();
	}

	public override bool Equals(object that)
	{
		if (that is LocalConversionItem localConversionItem)
		{
			return Ucid.Equals(localConversionItem.Ucid);
		}
		return false;
	}

	public override int GetHashCode()
	{
		return Ucid.GetHashCode();
	}

	public override string GetLocalSourceFileName()
	{
		return m_inputTempFile;
	}

	public override string GetLocalOutputDirectory()
	{
		return Path.GetDirectoryName(m_outputTempFile);
	}

	public override string GetLocalSourceDirectory()
	{
		return Path.GetDirectoryName(GetLocalSourceFileName());
	}

	public override IEnumerable<string> GetLocalDirectories()
	{
		yield return GetLocalSourceDirectory();
		if (m_tempDirectory != null)
		{
			yield return m_tempDirectory;
		}
	}

	public override WorkerType GetWorkerTypes()
	{
		return WorkerType.WorkerType1;
	}

	internal void CreateLocalWorkerRequest()
	{
		base.WorkerRequest = new LocalWorkerRequest(base.Guid, GetWorkerSettings());
	}

	public override bool ValidateOutputFilename(string fullyQualifiedName)
	{
		return true;
	}

	public override void OnWorkerAssigned(IAppWorker worker)
	{
		Log.TraceTag(1832021626u, Log.Category.ServiceInit, Log.Level.Info, "{0:T}: Assigned to local worker process: {1:X} ({1}; worker id = {2})", this, worker.Process.Id, worker.Guid);
		ConversionServiceApplication conversionServiceApplication = (ConversionServiceApplication)SPIisWebServiceApplication.Current;
		ConversionServiceApplicationHost currentServiceHostOrThrow = conversionServiceApplication.GetCurrentServiceHostOrThrow();
		currentServiceHostOrThrow.LocalController.RegisterLocalWorkerProcess(worker.Process.Id);
		ConversionStopwatch = Log.StartPerfStopwatch();
		string text = m_settings["TempDirectory"];
		if (text == null)
		{
			Log.TraceTag(1913954u, Log.Category.SyncJob, Log.Level.Error, "service App's TempDirectory hasn't been setup or passed to this convert request yet");
			throw new InvalidOperationException("service App's TempDirectory hasn't been setup or passed to this convert request yet");
		}
		string text2 = Path.Combine(text, worker.Process.Id.ToString("X", CultureInfo.InvariantCulture));
		DirectoryInfo directoryInfo = new DirectoryInfo(text2);
		if (!directoryInfo.Exists)
		{
			directoryInfo.Create();
		}
		m_tempDirectory = text2;
	}

	protected override void OnWorkerFinished(bool success, RequestEntry entry)
	{
	}
}
