#define TRACE
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Client;

public sealed class WindowsPlatformService : PlatformService
{
	private const string REGKEY_CSOM = "SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Csom";

	private const string REGVAL_CSOMDIR = "CsomDir";

	private const string ElementNameAssemblyName = "PortableAssemblyName";

	private static object s_lock = new object();

	private string m_idcrlEnvironment;

	private static TraceSource s_authTraceSource;

	private static TraceSource s_requestTraceSource;

	private static TraceSource s_generalTraceSource;

	private static bool s_assemblyLoadEventInited;

	private static string s_setupDirectory;

	private static bool s_registeredAssemblyLoaded;

	protected override string IdcrlServiceEnvironment
	{
		get
		{
			string text = m_idcrlEnvironment;
			if (text == null)
			{
				text = "production";
				RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\MSOIdentityCRL");
				if (registryKey != null)
				{
					string strA = (string)registryKey.GetValue("ServiceEnvironment", null);
					if (string.Compare(strA, "INT-MSO", StringComparison.OrdinalIgnoreCase) == 0)
					{
						text = "INT-MSO";
					}
					registryKey.Close();
				}
				m_idcrlEnvironment = text;
			}
			return text;
		}
	}

	private static TraceSource AuthTraceSource
	{
		get
		{
			if (s_authTraceSource == null)
			{
				lock (s_lock)
				{
					if (s_authTraceSource == null)
					{
						s_authTraceSource = new TraceSource("CSOMAuth");
					}
				}
			}
			return s_authTraceSource;
		}
	}

	private static TraceSource RequestTraceSource
	{
		get
		{
			if (s_requestTraceSource == null)
			{
				lock (s_lock)
				{
					if (s_requestTraceSource == null)
					{
						s_requestTraceSource = new TraceSource("CSOMRequest");
					}
				}
			}
			return s_requestTraceSource;
		}
	}

	private static TraceSource GeneralTraceSource
	{
		get
		{
			if (s_generalTraceSource == null)
			{
				lock (s_lock)
				{
					if (s_generalTraceSource == null)
					{
						s_generalTraceSource = new TraceSource("CSOMGeneral");
					}
				}
			}
			return s_generalTraceSource;
		}
	}

	protected override Task<IEnumerable<Assembly>> GetClientTypeAssembliesAsync()
	{
		EnsureLoadAssembliesDefinedInProgramFiles();
		IEnumerable<Assembly> assemblies = AppDomain.CurrentDomain.GetAssemblies();
		EnsureInitAssemblyLoadEvent();
		return Task.FromResult(assemblies);
	}

	protected override void InitWebRequest(ClientRuntimeContext context, HttpWebRequest request)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		base.InitWebRequest(context, request);
		request.Timeout = context.RequestTimeout;
	}

	protected override void SendTraceTag(uint tagId, ClientTraceCategory category, ClientTraceLevel traceLevel, string format, params object[] args)
	{
		(category switch
		{
			ClientTraceCategory.Authentication => AuthTraceSource, 
			ClientTraceCategory.Request => RequestTraceSource, 
			_ => GeneralTraceSource, 
		}).TraceEvent(traceLevel switch
		{
			ClientTraceLevel.High => TraceEventType.Error, 
			ClientTraceLevel.Medium => TraceEventType.Information, 
			_ => TraceEventType.Verbose, 
		}, (int)tagId, format, args);
	}

	private static void EnsureInitAssemblyLoadEvent()
	{
		if (s_assemblyLoadEventInited)
		{
			return;
		}
		lock (s_lock)
		{
			if (!s_assemblyLoadEventInited)
			{
				AppDomain.CurrentDomain.AssemblyLoad += CurrentDomain_AssemblyLoad;
				s_assemblyLoadEventInited = true;
			}
		}
	}

	private static void CurrentDomain_AssemblyLoad(object sender, AssemblyLoadEventArgs args)
	{
		Task task = ClientRuntimeContext.AddClientTypeAssemblyAsync(args.LoadedAssembly);
		task.Wait();
	}

	private static string GetSetupDirectory()
	{
		string text = s_setupDirectory;
		if (text == null)
		{
			RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Csom");
			if (registryKey != null)
			{
				text = (string)registryKey.GetValue("CsomDir");
				registryKey.Close();
			}
			if (text == null)
			{
				text = string.Empty;
			}
			s_setupDirectory = text;
		}
		return text;
	}

	private static void EnsureLoadAssembliesDefinedInProgramFiles()
	{
		if (s_registeredAssemblyLoaded)
		{
			return;
		}
		lock (s_lock)
		{
			if (!s_registeredAssemblyLoaded)
			{
				LoadAssembliesDefinedInProgramFiles();
				s_registeredAssemblyLoaded = true;
			}
		}
	}

	private static void LoadAssembliesDefinedInProgramFiles()
	{
		string setupDirectory = GetSetupDirectory();
		if (string.IsNullOrEmpty(setupDirectory))
		{
			return;
		}
		setupDirectory = Path.Combine(setupDirectory, "TypeAssemblies");
		if (!Directory.Exists(setupDirectory))
		{
			return;
		}
		string[] files = Directory.GetFiles(setupDirectory, "ClientTypeAssembly.*.xml");
		foreach (string path in files)
		{
			try
			{
				using TextReader input = File.OpenText(path);
				using XmlReader reader = XmlReader.Create(input);
				XDocument xDocument = XDocument.Load(reader);
				foreach (XElement item in xDocument.Root.Elements(XName.Get("PortableAssemblyName")))
				{
					try
					{
						Assembly.Load(item.Value);
					}
					catch (Exception ex)
					{
						if (IsFatalException(ex))
						{
							throw;
						}
					}
				}
			}
			catch (Exception ex2)
			{
				if (IsFatalException(ex2))
				{
					throw;
				}
			}
		}
	}

	private static bool IsFatalException(Exception ex)
	{
		if (!(ex is AccessViolationException) && !(ex is AppDomainUnloadedException) && !(ex is OutOfMemoryException) && !(ex is StackOverflowException))
		{
			return ex is ThreadAbortException;
		}
		return true;
	}
}
