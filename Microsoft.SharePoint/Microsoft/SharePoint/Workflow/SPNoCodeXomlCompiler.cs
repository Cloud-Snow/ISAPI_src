using System;
using System.CodeDom.Compiler;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Workflow.ComponentModel.Compiler;
using System.Xml;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Workflow;

internal class SPNoCodeXomlCompiler
{
	private sealed class SubCompiler : MarshalByRefObject
	{
		public override object InitializeLifetimeService()
		{
			return null;
		}

		public void DoCompile(WorkflowCompilerParameters parameters, string xomlSource, string assemblyName, ref CompilationPacket packet, ref DirectoryInfo tempDir)
		{
			tempDir = null;
			string pathToAssembly = null;
			DirectoryInfo tempDirAnon = null;
			CompilerErrorCollection errors = null;
			int num = -1;
			try
			{
				WorkflowCompiler compiler = new WorkflowCompiler();
				parameters.TempFiles.KeepFiles = false;
				num = 0;
				AddReferenceableAssemblies(parameters);
				num = 1;
				WorkflowCompilerResults results = null;
				SecurityContext.RunAsProcess(delegate
				{
					string[] array = new string[1];
					string text = parameters.TempFiles.AddExtension("xoml", keepFile: false);
					Stream stream = new FileStream(text, FileMode.Create, FileAccess.Write, FileShare.Read);
					try
					{
						using (StreamWriter streamWriter = new StreamWriter(stream, Encoding.UTF8))
						{
							streamWriter.Write(xomlSource);
							streamWriter.Flush();
						}
						array[0] = text;
						if (assemblyName != null && assemblyName.Length > 0)
						{
							while (tempDirAnon == null)
							{
								try
								{
									tempDirAnon = Directory.CreateDirectory(Path.GetTempPath() + "\\" + Guid.NewGuid());
								}
								catch
								{
								}
							}
							parameters.OutputAssembly = tempDirAnon.FullName + "\\" + assemblyName;
						}
						try
						{
							results = compiler.Compile(parameters, array);
						}
						catch (FileLoadException e)
						{
							if (Marshal.GetHRForException(e) == -2146233343)
							{
								ULSEvent.eventWSS_FailedToLoadAssemblyWithDifferentGrantSet.Send(assemblyName);
							}
							throw;
						}
						if (results != null)
						{
							errors = results.Errors;
							if (results.PathToAssembly != null)
							{
								pathToAssembly = results.PathToAssembly;
							}
						}
					}
					finally
					{
						stream.Close();
					}
				});
				packet.PathToAssembly = pathToAssembly;
				packet.Errors = errors;
			}
			catch (Exception ex)
			{
				string output = "Workflow Compile Failed: {0}";
				if (num == 0)
				{
					output = "Workflow Compile Failed while loading AuthorizedTypes from config: {0}";
				}
				ULS.SendTraceTag(2020435560u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, output, ex.Message);
				throw new SPException(ex.Message);
			}
			finally
			{
				tempDir = tempDirAnon;
			}
		}

		private static void AddReferenceableAssemblies(WorkflowCompilerParameters theParameters)
		{
			foreach (DictionaryEntry referencedAssembly in ReferencedAssemblies)
			{
				if (referencedAssembly.Key != null && referencedAssembly.Value != null)
				{
					theParameters.ReferencedAssemblies.Add(((Assembly)referencedAssembly.Value).Location);
				}
			}
		}
	}

	private sealed class ActivityBindCheck
	{
		private const int MaxBindLength = 50;

		private string fromId;

		private string FromProp;

		private string ToId;

		private string ToProp;

		private int bindLength;

		private bool resolved;

		private readonly char[] delimiters = new char[5] { '{', ' ', ',', '=', '}' };

		public string FromId
		{
			get
			{
				return fromId;
			}
			set
			{
				fromId = value.Trim();
			}
		}

		public string BindTo => ToId + "/" + ToProp;

		public string BindFrom => FromId + "/" + FromProp;

		private int FindPart(int start, string partToFind, string[] parts, bool stopOnFirstMismatch = false)
		{
			if (start < 0)
			{
				return -1;
			}
			for (int i = start; i < parts.Length; i++)
			{
				if (!string.IsNullOrWhiteSpace(parts[i]))
				{
					if (string.IsNullOrEmpty(partToFind) || string.Compare(partToFind, parts[i], StringComparison.InvariantCultureIgnoreCase) == 0)
					{
						return i;
					}
					if (stopOnFirstMismatch)
					{
						return -1;
					}
				}
			}
			return -1;
		}

		public ActivityBindCheck(string fromProp, string bindValue)
		{
			FromProp = fromProp.Trim();
			try
			{
				string[] array = bindValue.Trim().Split(delimiters);
				int num = FindPart(0, "activitybind", array, stopOnFirstMismatch: true);
				num = FindPart(num + 1, "", array);
				if (string.Compare("path", array[num], StringComparison.InvariantCultureIgnoreCase) != 0)
				{
					if (string.Compare("name", array[num], StringComparison.InvariantCultureIgnoreCase) == 0)
					{
						num = FindPart(num + 1, "", array);
					}
					ToId = array[num];
					num = FindPart(num + 1, "path", array, stopOnFirstMismatch: true);
					num = FindPart(num + 1, "", array);
					ToProp = array[num];
				}
				else
				{
					num = FindPart(num + 1, "", array);
					ToProp = array[num];
					num = FindPart(num + 1, "name", array, stopOnFirstMismatch: true);
					num = FindPart(num + 1, "", array);
					ToId = array[num];
				}
			}
			catch
			{
				ToId = string.Empty;
				ToProp = string.Empty;
			}
		}

		private int GetBindLength(Dictionary<string, ActivityBindCheck> allBinds, int depth)
		{
			if (resolved)
			{
				if (bindLength >= 50)
				{
					ULS.SendTraceTag(4576475u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Found Recursive XOML node at {0},{1}", BindFrom, BindTo);
				}
				return bindLength;
			}
			bindLength = 50;
			resolved = true;
			if (depth >= 50)
			{
				ULS.SendTraceTag(4576476u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Found MaxBindLength XOML node at {0},{1}", BindFrom, BindTo);
				return bindLength;
			}
			if (!allBinds.TryGetValue(BindTo, out var value))
			{
				bindLength = 1;
			}
			else
			{
				bindLength = 1 + value.GetBindLength(allBinds, depth + 1);
			}
			return bindLength;
		}

		public bool Validate(Dictionary<string, ActivityBindCheck> allBinds)
		{
			bool flag = GetBindLength(allBinds, 0) < 50;
			if (!flag)
			{
				ULS.SendTraceTag(4576477u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Found poorly formed XOML node at {0},{1}", BindFrom, BindTo);
			}
			return flag;
		}
	}

	private sealed class ActivityBindCheckCollection : List<ActivityBindCheck>
	{
	}

	private sealed class ActivityBindCheckGroup : Dictionary<string, ActivityBindCheck>
	{
		public void AddRange(string fromId, ActivityBindCheckCollection range)
		{
			if (string.IsNullOrEmpty(fromId))
			{
				return;
			}
			foreach (ActivityBindCheck item in range)
			{
				item.FromId = fromId;
				Add(item.BindFrom, item);
			}
		}

		public bool Validate()
		{
			using (Enumerator enumerator = GetEnumerator())
			{
				while (enumerator.MoveNext())
				{
					KeyValuePair<string, ActivityBindCheck> current = enumerator.Current;
					if (!current.Value.Validate(this))
					{
						ULS.SendTraceTag(4576478u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "This XOML has errors in node: {0}.  It will not be run.", current.Key);
						return false;
					}
				}
			}
			return true;
		}
	}

	private static bool _recursing;

	private static Hashtable _referencedAssemblies;

	public static Hashtable ReferencedAssemblies
	{
		get
		{
			if (_referencedAssemblies == null)
			{
				using (SPInitializeOnceLock.AcquireWriterLock())
				{
					if (_referencedAssemblies == null)
					{
						_referencedAssemblies = new Hashtable();
						List<AuthorizedType> authorizedTypesNoSite = SPWorkflowManager.GetAuthorizedTypesNoSite("System.Workflow.ComponentModel.WorkflowCompiler/authorizedTypes");
						if (authorizedTypesNoSite != null)
						{
							foreach (AuthorizedType item in authorizedTypesNoSite)
							{
								if (string.Compare(item.Authorized, "true", StringComparison.OrdinalIgnoreCase) != 0 || _referencedAssemblies.Contains(item.Assembly))
								{
									continue;
								}
								Assembly assembly = null;
								if (!string.IsNullOrEmpty(item.Assembly))
								{
									try
									{
										assembly = Assembly.Load(item.Assembly);
									}
									catch
									{
									}
								}
								if (null != assembly)
								{
									_referencedAssemblies.Add(item.Assembly, assembly);
								}
							}
						}
					}
				}
			}
			return _referencedAssemblies;
		}
	}

	public static bool AssemblyNameCouldBeNoCodeXoml(string assemblyName)
	{
		if (assemblyName != null && assemblyName.StartsWith("<Xoml"))
		{
			return assemblyName.EndsWith(".dll>");
		}
		return false;
	}

	public static Assembly LoadXomlAssembly(SPWorkflowAssociation association, SPWeb web)
	{
		string codeBesideAssm = association.TemplateIdSet.CodeBesideAssm;
		if (SPWorkflowNoCodeSupport.ConvertAssmNameToXomlAndRulesInfo(codeBesideAssm, out var docLibID, out var xomlID, out var xomlVer, out var rulesID, out var rulesVer))
		{
			byte[] array = null;
			byte[] rulesBytes = null;
			bool forceNewAppDomain = true;
			if (association.BaseTemplate.IsDeclarative && !association.BaseTemplate.IsPrivateTemplate && (string)association.BaseTemplate["Visibility"] == "RootPublic")
			{
				web = web.Site.RootWeb;
			}
			if (association.BaseTemplate["CompileVersion"] != null)
			{
				Version version = new Version((string)association.BaseTemplate["CompileVersion"]);
				Version version2 = typeof(SPWinOeHostServices).Assembly.GetName().Version;
				forceNewAppDomain = version.Major != version2.Major;
			}
			array = SPWorkflowNoCodeSupport.LoadWorkflowBytes(web, docLibID, xomlID, xomlVer, out var userid);
			association.BaseTemplate.OwnerID = userid;
			if (rulesID >= 0)
			{
				ULS.SendTraceTag(3213391u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Loading rules on association '{0}', List={1}, ID={2}, Ver={3}", association.Name, docLibID.ToString(), rulesID.ToString(CultureInfo.InvariantCulture), rulesVer.ToString(CultureInfo.InvariantCulture));
				rulesBytes = SPWorkflowNoCodeSupport.LoadWorkflowBytes(web, docLibID, rulesID, rulesVer);
			}
			ULS.SendTraceTag(1701148209u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Workflow on association '{0}' is about to be compiled", association.Name);
			CompilationPacket compilationPacket = CompileBytes(array, rulesBytes, doTestCompilation: false, codeBesideAssm.Substring(1, codeBesideAssm.Length - 2), web, forceNewAppDomain);
			ULS.SendTraceTag(1702312049u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Workflow on association '{0}' has been compiled", association.Name);
			CompilerErrorCollection errors = compilationPacket.Errors;
			if (errors.HasErrors && errors.Count > 0)
			{
				string text = BuildErrorString(errors);
				ULS.SendTraceTag(3213392u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Workflow on association '{0}' compile had errors: {1}", association.Name, text);
				throw new SPException(text);
			}
			return compilationPacket.CompiledAssembly;
		}
		return null;
	}

	public static Assembly LoadXomlFallbackAssembly(string name, SPWeb web)
	{
		if (SPWorkflowNoCodeSupport.ConvertAssmNameToXomlAndRulesInfo(name, out var docLibID, out var xomlID, out var xomlVer, out var rulesID, out var rulesVer))
		{
			byte[] array = null;
			byte[] array2 = null;
			web = web.Site.RootWeb;
			if (xomlVer > SPFile.MAX_MINORVERSION || (rulesID >= 0 && rulesVer > SPFile.MAX_MINORVERSION))
			{
				return null;
			}
			array = SPWorkflowNoCodeSupport.LoadWorkflowFallbackBytes(web, docLibID, xomlID);
			if (array == null)
			{
				return null;
			}
			if (rulesID >= 0)
			{
				array2 = SPWorkflowNoCodeSupport.LoadWorkflowFallbackBytes(web, docLibID, rulesID);
				if (array2 == null)
				{
					return null;
				}
			}
			string assemblyName = name.Substring(1, name.Length - 5) + "fallback.dll";
			CompilationPacket compilationPacket = CompileBytes(array, array2, doTestCompilation: false, assemblyName, web, forceNewAppDomain: true);
			CompilerErrorCollection errors = compilationPacket.Errors;
			if (errors.HasErrors && errors.Count > 0)
			{
				throw new SPException(BuildErrorString(errors));
			}
			return compilationPacket.CompiledAssembly;
		}
		return null;
	}

	public static CompilationPacket CompileBytes(byte[] xomlBytes, byte[] rulesBytes, bool doTestCompilation, string assemblyName, SPWeb web, bool forceNewAppDomain)
	{
		DirectoryInfo tempDir = null;
		WorkflowCompilerParameters parameters = new WorkflowCompilerParameters();
		try
		{
			CompilationPacket packet = new CompilationPacket();
			string text = ".dll";
			Assembly workflowAssembly = null;
			if (!string.IsNullOrEmpty(assemblyName))
			{
				string text2 = assemblyName;
				if (text2.EndsWith(text, StringComparison.OrdinalIgnoreCase))
				{
					text2 = text2.Substring(0, text2.Length - text.Length);
				}
				Assembly[] assemblies = AppDomain.CurrentDomain.GetAssemblies();
				Assembly[] array = assemblies;
				foreach (Assembly assembly in array)
				{
					if (new AssemblyName(assembly.FullName).Name == text2)
					{
						workflowAssembly = assembly;
						break;
					}
				}
			}
			if (workflowAssembly == null)
			{
				Encoding uTF = Encoding.UTF8;
				string text3 = uTF.GetString(xomlBytes);
				uint? userDefinedWorkflowMaximumComplexity = web.Site.WebApplication.UserDefinedWorkflowMaximumComplexity;
				int num = 0;
				bool flag = rulesBytes != null && rulesBytes.Length > 0;
				string text4 = null;
				StringReader input = new StringReader(text3);
				using (XmlTextReader xmlTextReader = new XmlTextReader(input))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					if (xmlTextReader.MoveToContent() == XmlNodeType.Element && xmlTextReader.MoveToAttribute("x:Name"))
					{
						text4 = xmlTextReader.Value;
						xmlTextReader.MoveToElement();
					}
					if (userDefinedWorkflowMaximumComplexity.HasValue)
					{
						ActivityBindCheckGroup activityBindCheckGroup = new ActivityBindCheckGroup();
						using (XmlReader xmlReader = xmlTextReader.ReadSubtree())
						{
							while (xmlReader.Read() && num <= userDefinedWorkflowMaximumComplexity)
							{
								if (xmlReader.NodeType != XmlNodeType.Element || !xmlReader.IsStartElement())
								{
									continue;
								}
								num++;
								string fromId = null;
								ActivityBindCheckCollection activityBindCheckCollection = new ActivityBindCheckCollection();
								for (int j = 0; j < xmlReader.AttributeCount; j++)
								{
									xmlReader.MoveToAttribute(j);
									if (xmlReader.NodeType == XmlNodeType.Attribute && xmlReader.Value.ToUpperInvariant().Contains("ACTIVITYBIND"))
									{
										num++;
										activityBindCheckCollection.Add(new ActivityBindCheck(xmlReader.Name, xmlReader.Value));
									}
									if (xmlReader.NodeType == XmlNodeType.Attribute && xmlReader.Name.ToUpperInvariant().EndsWith(":NAME"))
									{
										fromId = xmlReader.Value;
									}
								}
								activityBindCheckGroup.AddRange(fromId, activityBindCheckCollection);
							}
						}
						if (!activityBindCheckGroup.Validate() && web.Site.WebApplication.BlockMalformedXOMLWorkflows)
						{
							ULS.SendTraceTag(4576474u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.High, "Workflow dll {0} failed to compile because it contains poorly formed XOML.", assemblyName);
							throw new SPException();
						}
					}
				}
				if (userDefinedWorkflowMaximumComplexity.HasValue && num > userDefinedWorkflowMaximumComplexity)
				{
					ULS.SendTraceTag(2418524u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Workflow dll {0} failed to compile because it exceeded UserDefinedWorkflowMaximumComplexity of {1}, nodecount of {2}", assemblyName, userDefinedWorkflowMaximumComplexity, num);
					throw new SPException();
				}
				ULS.SendTraceTag(3213393u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Workflow dll {0} starting compile with max complexity of {1}, nodecount of {2}", assemblyName, userDefinedWorkflowMaximumComplexity, num);
				if (!CompatibilityParser.IsValidLanguageIndependentIdentifier(text4))
				{
					throw new SPException();
				}
				SecurityContext.RunAsProcess(delegate
				{
					try
					{
						DirectoryInfo directoryInfo = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString()));
						if (directoryInfo != null)
						{
							parameters.TempFiles = new TempFileCollection(directoryInfo.FullName);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6893654u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Workflow dll {0} failed to create TempFileCollection at {1}, {2}.", assemblyName, parameters.TempFiles.TempDir, ex.Message);
					}
				});
				if (flag)
				{
					WriteRules(parameters, rulesBytes, text4);
				}
				parameters.CompilerOptions += " /checktypes /nocode ";
				parameters.IncludeDebugInformation = false;
				bool flag2 = !forceNewAppDomain && AppDomain.CurrentDomain.SetupInformation.ConfigurationFile.EndsWith("\\web.config", StringComparison.InvariantCultureIgnoreCase);
				if (!flag2)
				{
					DoCompileNewAppDomain(parameters, text3, assemblyName, web, ref packet, ref tempDir);
				}
				if (flag2)
				{
					DoCompileSameAppDomain(parameters, text3, assemblyName, ref packet, ref tempDir);
				}
				SecurityContext.RunAsProcess(delegate
				{
					if (packet.PathToAssembly != null)
					{
						workflowAssembly = Assembly.Load(File.ReadAllBytes(packet.PathToAssembly));
						try
						{
							if (packet.PathToAssembly != null)
							{
								File.Delete(packet.PathToAssembly);
							}
						}
						catch (IOException)
						{
						}
					}
				});
			}
			else
			{
				packet.Errors = new CompilerErrorCollection();
			}
			packet.CompiledAssembly = workflowAssembly;
			return packet;
		}
		catch
		{
			throw;
		}
		finally
		{
			try
			{
				SecurityContext.RunAsProcess(delegate
				{
					if (tempDir != null)
					{
						tempDir.Delete();
					}
					foreach (string tempFile in parameters.TempFiles)
					{
						try
						{
							File.Delete(tempFile);
						}
						catch (IOException)
						{
						}
					}
					if (!string.IsNullOrEmpty(parameters.TempFiles.TempDir))
					{
						try
						{
							Directory.Delete(parameters.TempFiles.TempDir);
						}
						catch (IOException ex2)
						{
							ULS.SendTraceTag(6893655u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Workflow dll {0} failed to remove TempFiles in {1} , {2}", assemblyName, parameters.TempFiles.TempDir, ex2.Message);
						}
					}
				});
			}
			catch
			{
			}
		}
	}

	internal static void WriteRules(WorkflowCompilerParameters parameters, byte[] rulesBytes, string workflowClassName)
	{
		Encoding encoding = Encoding.UTF8;
		string rulesSource = encoding.GetString(rulesBytes);
		FileStream tempRulesFile = null;
		try
		{
			SecurityContext.RunAsProcess(delegate
			{
				string path = parameters.TempFiles.AddExtension("rules");
				tempRulesFile = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read);
				using (StreamWriter streamWriter = new StreamWriter(tempRulesFile, encoding))
				{
					streamWriter.Write(rulesSource);
					streamWriter.Flush();
					streamWriter.Close();
				}
				tempRulesFile.Close();
			});
		}
		catch
		{
			throw;
		}
		parameters.CompilerOptions = " /resource:\"" + tempRulesFile.Name + "\"," + workflowClassName + ".rules ";
	}

	public static void DoCompileSameAppDomain(WorkflowCompilerParameters parameters, string xomlSource, string assemblyName, ref CompilationPacket packet, ref DirectoryInfo tempDir)
	{
		SubCompiler subCompiler = new SubCompiler();
		subCompiler.DoCompile(parameters, xomlSource, assemblyName, ref packet, ref tempDir);
	}

	public static void DoCompileNewAppDomain(WorkflowCompilerParameters parameters, string xomlSource, string assemblyName, SPWeb web, ref CompilationPacket packet, ref DirectoryInfo tempDir)
	{
		Type compilerType = typeof(SubCompiler);
		AppDomain theDomain = null;
		DirectoryInfo tempDirAnon = null;
		CompilationPacket packetOut = new CompilationPacket();
		try
		{
			SecurityContext.RunAsProcess(delegate
			{
				AppDomainSetup setupInformation = AppDomain.CurrentDomain.SetupInformation;
				AppDomainSetup appDomainSetup = new AppDomainSetup
				{
					ApplicationBase = setupInformation.ApplicationBase,
					ActivationArguments = setupInformation.ActivationArguments,
					AppDomainInitializer = setupInformation.AppDomainInitializer,
					AppDomainInitializerArguments = setupInformation.AppDomainInitializerArguments,
					ApplicationName = setupInformation.ApplicationName
				};
				if (setupInformation.ApplicationTrust != null)
				{
					appDomainSetup.ApplicationTrust = setupInformation.ApplicationTrust;
				}
				appDomainSetup.CachePath = setupInformation.CachePath;
				appDomainSetup.DisallowApplicationBaseProbing = setupInformation.DisallowApplicationBaseProbing;
				appDomainSetup.DisallowBindingRedirects = setupInformation.DisallowBindingRedirects;
				appDomainSetup.DisallowCodeDownload = setupInformation.DisallowCodeDownload;
				appDomainSetup.DisallowPublisherPolicy = setupInformation.DisallowPublisherPolicy;
				appDomainSetup.DynamicBase = setupInformation.DynamicBase;
				appDomainSetup.LicenseFile = setupInformation.LicenseFile;
				appDomainSetup.LoaderOptimization = setupInformation.LoaderOptimization;
				appDomainSetup.PrivateBinPath = setupInformation.PrivateBinPath;
				appDomainSetup.PrivateBinPathProbe = setupInformation.PrivateBinPathProbe;
				appDomainSetup.ShadowCopyDirectories = setupInformation.ShadowCopyDirectories;
				appDomainSetup.ShadowCopyFiles = setupInformation.ShadowCopyFiles;
				appDomainSetup.ConfigurationFile = SPWorkflowManager.GetWorkflowConfigurationFile(web.Site, allowCreate: true);
				appDomainSetup.AppDomainInitializer = OnCreateAppDomain;
				theDomain = AppDomain.CreateDomain("WSSCompilerDomain", null, appDomainSetup);
				if (theDomain != null && theDomain.CreateInstanceAndUnwrap(compilerType.Assembly.FullName, compilerType.FullName) is SubCompiler subCompiler)
				{
					subCompiler.DoCompile(parameters, xomlSource, assemblyName, ref packetOut, ref tempDirAnon);
					SubCompiler subCompiler2 = null;
				}
			});
			tempDir = tempDirAnon;
			packet.PathToAssembly = packetOut.PathToAssembly;
			packet.Errors = packetOut.Errors;
		}
		catch
		{
			throw;
		}
		finally
		{
			if (theDomain != null)
			{
				AppDomain.Unload(theDomain);
			}
		}
	}

	public static void OnCreateAppDomain(string[] args)
	{
		if (AppDomain.CurrentDomain.FriendlyName == "CompilerDomain")
		{
			AppDomain.CurrentDomain.AssemblyResolve += ResolveWorkflowAssembly;
		}
	}

	public static Assembly ResolveWorkflowAssembly(object sender, ResolveEventArgs args)
	{
		if (_recursing)
		{
			return null;
		}
		try
		{
			_recursing = true;
			string name = args.Name;
			AssemblyName assemblyName = SPAssemblyLoader.AssemblyNameFromString(name);
			if (assemblyName.GetPublicKeyToken() != null && assemblyName.GetPublicKeyToken().Length == 0)
			{
				assemblyName.SetPublicKeyToken(null);
			}
			Assembly assembly = Assembly.Load(assemblyName.FullName);
			if (ReferencedAssemblies[assembly.FullName] == null)
			{
				return null;
			}
			return assembly;
		}
		catch
		{
		}
		finally
		{
			_recursing = false;
		}
		return null;
	}

	public static string BuildErrorString(CompilerErrorCollection errors)
	{
		StringBuilder stringBuilder = new StringBuilder();
		XmlTextWriter xmlTextWriter = new XmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture));
		xmlTextWriter.WriteStartElement("Error");
		int count = errors.Count;
		for (int i = 0; i < count; i++)
		{
			WorkflowCompilerError workflowCompilerError = errors[i] as WorkflowCompilerError;
			xmlTextWriter.WriteStartElement("CompilerError");
			xmlTextWriter.WriteAttributeString("Line", workflowCompilerError.Line.ToString(CultureInfo.InvariantCulture));
			xmlTextWriter.WriteAttributeString("Column", workflowCompilerError.Column.ToString(CultureInfo.InvariantCulture));
			xmlTextWriter.WriteAttributeString("Text", workflowCompilerError.ErrorText);
			xmlTextWriter.WriteEndElement();
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.Flush();
		xmlTextWriter.Close();
		return stringBuilder.ToString();
	}
}
