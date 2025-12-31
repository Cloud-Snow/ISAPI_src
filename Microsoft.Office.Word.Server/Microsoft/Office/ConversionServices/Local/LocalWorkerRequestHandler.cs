using System;
using System.Diagnostics;
using System.IO;
using Microsoft.Office.Web.Common.RequestPipe;
using Microsoft.Office.Web.Conversion.Framework;
using Microsoft.Office.Web.Conversion.ViewerInterface;

namespace Microsoft.Office.ConversionServices.Local;

internal sealed class LocalWorkerRequestHandler : IRequestHandler, IFormattable, IDisposable
{
	private bool m_disposed;

	private IViewerServer m_viewerServer;

	private AppManagerProxy m_appManagerProxy;

	private LocalWorkerRequest m_workerRequest;

	private string m_inputFile;

	internal LocalWorkerRequestHandler(IViewerServer viewerServer, AppManagerProxy appManagerProxy)
	{
		m_viewerServer = viewerServer;
		m_appManagerProxy = appManagerProxy;
	}

	void IRequestHandler.Initialize(WorkerRequest request, FileItem fileItem)
	{
		m_workerRequest = (LocalWorkerRequest)request;
		m_inputFile = fileItem.FileName;
		m_appManagerProxy.RegisterInputItem(fileItem);
		m_appManagerProxy.RegisterRequestHandler(this);
	}

	ConversionResponse IRequestHandler.Execute()
	{
		Stopwatch stopwatch = new Stopwatch();
		Log.TraceTag(1832020845u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Opening document", this);
		stopwatch.Start();
		ServerResult serverResult = m_viewerServer.OpenDocument(ViewFormat.Docx, m_inputFile);
		stopwatch.Stop();
		Log.TraceTag(1832020846u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Open complete: {1}; time = {2:N} ms", this, serverResult.ServerResultCode, stopwatch.ElapsedMilliseconds);
		if (serverResult != ServerResult.Success)
		{
			return new ConversionResponse(serverResult);
		}
		stopwatch.Reset();
		Log.TraceTag(1832020847u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Saving document", this);
		stopwatch.Start();
		serverResult = m_viewerServer.RenderSections(GetOutputFormat(), 0, 0);
		stopwatch.Stop();
		Log.TraceTag(1832020848u, Log.Category.SaveDocument, Log.Level.Verbose, "{0:T}: Save complete: {1}; time = {2:N} ms", this, serverResult.ServerResultCode, stopwatch.ElapsedMilliseconds);
		return new ConversionResponse(serverResult);
	}

	ServerResult IRequestHandler.ExecuteExtraWork()
	{
		return ServerResult.Success;
	}

	void IRequestHandler.Cleanup()
	{
		m_viewerServer.CloseDocument();
		m_appManagerProxy.UnregisterRequestHandler();
		m_workerRequest = null;
	}

	void IRequestHandler.ReportUnManagedUnhandledException(IntPtr exceptionPointers)
	{
		m_viewerServer.ReportUnManagedUnhandledException(exceptionPointers);
	}

	IAppSettings IRequestHandler.GetSettings()
	{
		return m_workerRequest.Settings;
	}

	bool IRequestHandler.IsFileTypeEnabled(string fileExtension)
	{
		return true;
	}

	private ViewFormat GetOutputFormat()
	{
		string value = null;
		if (m_workerRequest.Settings.TryGetValue("outputFile", ref value))
		{
			string text = Path.GetExtension(value).ToLowerInvariant();
			if (text == ".rtf")
			{
				return ViewFormat.Rtf;
			}
		}
		return ViewFormat.Docx;
	}

	private void Dispose(bool managed)
	{
		if (m_disposed)
		{
			return;
		}
		if (managed)
		{
			if (m_appManagerProxy != null)
			{
				m_appManagerProxy.Dispose();
				m_appManagerProxy = null;
			}
			m_viewerServer = null;
			m_workerRequest = null;
		}
		m_disposed = true;
	}

	void IDisposable.Dispose()
	{
		Dispose(managed: true);
		GC.SuppressFinalize(this);
	}

	public string ToString(string format, IFormatProvider formatProvider)
	{
		if (string.Equals(format, "T", StringComparison.Ordinal))
		{
			if (m_workerRequest == null)
			{
				return "Request Handler";
			}
			return string.Format(formatProvider, "Request {0}", new object[1] { m_workerRequest.Guid });
		}
		return ToString();
	}
}
