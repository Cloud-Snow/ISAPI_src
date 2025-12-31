using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Xml.Linq;
using Windows.ApplicationModel;
using Windows.Storage;
using Windows.Storage.Streams;

namespace Microsoft.SharePoint.Client;

public sealed class WindowsStorePlatformService : PlatformService
{
	[CompilerGenerated]
	[StructLayout(LayoutKind.Auto)]
	private struct _003CGetClientTypeAssembliesAsync_003Ed__0 : IAsyncStateMachine
	{
		public int _003C_003E1__state;

		public AsyncTaskMethodBuilder<IEnumerable<Assembly>> _003C_003Et__builder;

		public Package _003Cpackage_003E5__1;

		public StorageFolder _003Cfolder_003E5__2;

		public List<Assembly> _003Cret_003E5__3;

		public Task<IReadOnlyList<StorageFile>> _003CgetFilesTask_003E5__4;

		public StorageFile _003Cfile_003E5__5;

		public WindowsStorePlatformService _003C_003E4__this;

		public IEnumerator<StorageFile> _003C_003E7__wrap6;

		private ConfiguredTaskAwaiter<IReadOnlyList<StorageFile>> _003C_003Eu___0024awaiter7;

		private object _003C_003Et__stack;

		private TaskAwaiter<IEnumerable<string>> _003C_003Eu___0024awaiter8;

		private void MoveNext()
		{
			//IL_009b: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a0: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a5: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ab: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ad: Unknown result type (might be due to invalid IL or missing references)
			//IL_005d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0062: Unknown result type (might be due to invalid IL or missing references)
			//IL_0066: Unknown result type (might be due to invalid IL or missing references)
			//IL_006b: Unknown result type (might be due to invalid IL or missing references)
			//IL_00c2: Unknown result type (might be due to invalid IL or missing references)
			//IL_0155: Unknown result type (might be due to invalid IL or missing references)
			//IL_015a: Unknown result type (might be due to invalid IL or missing references)
			//IL_015f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0165: Unknown result type (might be due to invalid IL or missing references)
			//IL_0167: Unknown result type (might be due to invalid IL or missing references)
			//IL_007e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0080: Unknown result type (might be due to invalid IL or missing references)
			//IL_017c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0120: Unknown result type (might be due to invalid IL or missing references)
			//IL_0125: Unknown result type (might be due to invalid IL or missing references)
			//IL_0138: Unknown result type (might be due to invalid IL or missing references)
			//IL_013a: Unknown result type (might be due to invalid IL or missing references)
			IEnumerable<Assembly> result3;
			try
			{
				bool flag = true;
				IReadOnlyList<StorageFile> result;
				ConfiguredTaskAwaiter<IReadOnlyList<StorageFile>> val;
				IEnumerator<StorageFile> enumerator;
				switch (_003C_003E1__state)
				{
				default:
					_003Cpackage_003E5__1 = Package.Current;
					_003Cfolder_003E5__2 = _003Cpackage_003E5__1.InstalledLocation;
					_003Cret_003E5__3 = new List<Assembly>();
					_003CgetFilesTask_003E5__4 = _003Cfolder_003E5__2.GetFilesAsync().AsTask<IReadOnlyList<StorageFile>>();
					val = _003CgetFilesTask_003E5__4.ConfigureAwait(false).GetAwaiter();
					if (!val.IsCompleted)
					{
						_003C_003E1__state = 0;
						_003C_003Eu___0024awaiter7 = val;
						_003C_003Et__builder.AwaitUnsafeOnCompleted<ConfiguredTaskAwaiter<IReadOnlyList<StorageFile>>, _003CGetClientTypeAssembliesAsync_003Ed__0>(ref val, ref this);
						flag = false;
						return;
					}
					goto IL_00b9;
				case 0:
					val = _003C_003Eu___0024awaiter7;
					_003C_003Eu___0024awaiter7 = default(ConfiguredTaskAwaiter<IReadOnlyList<StorageFile>>);
					_003C_003E1__state = -1;
					goto IL_00b9;
				case 1:
					break;
					IL_00b9:
					result = val.GetResult();
					val = default(ConfiguredTaskAwaiter<IReadOnlyList<StorageFile>>);
					enumerator = ((IEnumerable<StorageFile>)result).GetEnumerator();
					_003C_003E7__wrap6 = enumerator;
					break;
				}
				try
				{
					int num = _003C_003E1__state;
					TaskAwaiter<IEnumerable<string>> val2;
					if (num == 1)
					{
						val2 = _003C_003Eu___0024awaiter8;
						_003C_003Eu___0024awaiter8 = default(TaskAwaiter<IEnumerable<string>>);
						_003C_003E1__state = -1;
						goto IL_0173;
					}
					while (_003C_003E7__wrap6.MoveNext())
					{
						_003Cfile_003E5__5 = _003C_003E7__wrap6.Current;
						if (!_003Cfile_003E5__5.Name.Equals("Microsoft.SharePoint.Client.config", StringComparison.OrdinalIgnoreCase))
						{
							continue;
						}
						val2 = GetProxyAssemblies(_003Cfile_003E5__5).GetAwaiter();
						if (!val2.IsCompleted)
						{
							_003C_003E1__state = 1;
							_003C_003Eu___0024awaiter8 = val2;
							_003C_003Et__builder.AwaitUnsafeOnCompleted<TaskAwaiter<IEnumerable<string>>, _003CGetClientTypeAssembliesAsync_003Ed__0>(ref val2, ref this);
							flag = false;
							return;
						}
						goto IL_0173;
					}
					goto end_IL_00d7;
					IL_0173:
					IEnumerable<string> result2 = val2.GetResult();
					val2 = default(TaskAwaiter<IEnumerable<string>>);
					IEnumerator<string> enumerator2 = result2.GetEnumerator();
					try
					{
						while (enumerator2.MoveNext())
						{
							string current = enumerator2.Current;
							AssemblyName assemblyRef = new AssemblyName(current);
							try
							{
								Assembly item = Assembly.Load(assemblyRef);
								_003Cret_003E5__3.Add(item);
							}
							catch (Exception)
							{
							}
						}
					}
					finally
					{
						if (flag)
						{
							enumerator2?.Dispose();
						}
					}
					end_IL_00d7:;
				}
				finally
				{
					if (flag && _003C_003E7__wrap6 != null)
					{
						_003C_003E7__wrap6.Dispose();
					}
				}
				result3 = _003Cret_003E5__3;
			}
			catch (Exception exception)
			{
				_003C_003E1__state = -2;
				_003C_003Et__builder.SetException(exception);
				return;
			}
			_003C_003E1__state = -2;
			_003C_003Et__builder.SetResult(result3);
		}

		[DebuggerHidden]
		private void SetStateMachine(IAsyncStateMachine param0)
		{
			_003C_003Et__builder.SetStateMachine(param0);
		}
	}

	[CompilerGenerated]
	[StructLayout(LayoutKind.Auto)]
	private struct _003CGetProxyAssemblies_003Ed__a : IAsyncStateMachine
	{
		public int _003C_003E1__state;

		public AsyncTaskMethodBuilder<IEnumerable<string>> _003C_003Et__builder;

		public StorageFile file;

		public List<string> _003Cret_003E5__b;

		public IRandomAccessStreamWithContentType _003Cstream_003E5__c;

		private TaskAwaiter<IRandomAccessStreamWithContentType> _003C_003Eu___0024awaiterd;

		private object _003C_003Et__stack;

		private void MoveNext()
		{
			//IL_005c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0061: Unknown result type (might be due to invalid IL or missing references)
			//IL_0066: Unknown result type (might be due to invalid IL or missing references)
			//IL_006c: Unknown result type (might be due to invalid IL or missing references)
			//IL_006e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0026: Unknown result type (might be due to invalid IL or missing references)
			//IL_002b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0083: Unknown result type (might be due to invalid IL or missing references)
			//IL_003e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0040: Unknown result type (might be due to invalid IL or missing references)
			IEnumerable<string> result2;
			try
			{
				bool flag = true;
				TaskAwaiter<IRandomAccessStreamWithContentType> val;
				if (_003C_003E1__state != 0)
				{
					_003Cret_003E5__b = new List<string>();
					val = file.OpenReadAsync().GetAwaiter<IRandomAccessStreamWithContentType>();
					if (!val.IsCompleted)
					{
						_003C_003E1__state = 0;
						_003C_003Eu___0024awaiterd = val;
						_003C_003Et__builder.AwaitUnsafeOnCompleted<TaskAwaiter<IRandomAccessStreamWithContentType>, _003CGetProxyAssemblies_003Ed__a>(ref val, ref this);
						flag = false;
						return;
					}
				}
				else
				{
					val = _003C_003Eu___0024awaiterd;
					_003C_003Eu___0024awaiterd = default(TaskAwaiter<IRandomAccessStreamWithContentType>);
					_003C_003E1__state = -1;
				}
				IRandomAccessStreamWithContentType result = val.GetResult();
				val = default(TaskAwaiter<IRandomAccessStreamWithContentType>);
				IRandomAccessStreamWithContentType val2 = result;
				_003Cstream_003E5__c = val2;
				StreamReader streamReader = new StreamReader(((IInputStream)(object)_003Cstream_003E5__c).AsStreamForRead());
				try
				{
					XDocument xDocument = XDocument.Load((TextReader)streamReader);
					XElement xElement = xDocument.Root.Element("proxyAssemblies");
					if (xElement != null)
					{
						IEnumerator<XElement> enumerator = xElement.Elements("proxyAssembly").GetEnumerator();
						try
						{
							while (enumerator.MoveNext())
							{
								XElement current = enumerator.Current;
								_003Cret_003E5__b.Add(current.Value.Trim());
							}
						}
						finally
						{
							if (flag)
							{
								enumerator?.Dispose();
							}
						}
					}
				}
				finally
				{
					if (flag)
					{
						((IDisposable)streamReader)?.Dispose();
					}
				}
				result2 = _003Cret_003E5__b;
			}
			catch (Exception exception)
			{
				_003C_003E1__state = -2;
				_003C_003Et__builder.SetException(exception);
				return;
			}
			_003C_003E1__state = -2;
			_003C_003Et__builder.SetResult(result2);
		}

		[DebuggerHidden]
		private void SetStateMachine(IAsyncStateMachine param0)
		{
			_003C_003Et__builder.SetStateMachine(param0);
		}
	}

	private const string ConfigFilePath = "Microsoft.SharePoint.Client.config";

	private const string XNameProxyAssemblies = "proxyAssemblies";

	private const string XNameProxyAssembly = "proxyAssembly";

	[AsyncStateMachine(typeof(_003CGetClientTypeAssembliesAsync_003Ed__0))]
	[DebuggerStepThrough]
	protected override Task<IEnumerable<Assembly>> GetClientTypeAssembliesAsync()
	{
		//IL_000a: Unknown result type (might be due to invalid IL or missing references)
		//IL_000f: Unknown result type (might be due to invalid IL or missing references)
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0023: Unknown result type (might be due to invalid IL or missing references)
		_003CGetClientTypeAssembliesAsync_003Ed__0 _003CGetClientTypeAssembliesAsync_003Ed__1 = default(_003CGetClientTypeAssembliesAsync_003Ed__0);
		_003CGetClientTypeAssembliesAsync_003Ed__1._003C_003E4__this = this;
		_003CGetClientTypeAssembliesAsync_003Ed__1._003C_003Et__builder = AsyncTaskMethodBuilder<IEnumerable<Assembly>>.Create();
		_003CGetClientTypeAssembliesAsync_003Ed__1._003C_003E1__state = -1;
		AsyncTaskMethodBuilder<IEnumerable<Assembly>> val = _003CGetClientTypeAssembliesAsync_003Ed__1._003C_003Et__builder;
		val.Start<_003CGetClientTypeAssembliesAsync_003Ed__0>(ref _003CGetClientTypeAssembliesAsync_003Ed__1);
		return _003CGetClientTypeAssembliesAsync_003Ed__1._003C_003Et__builder.Task;
	}

	[AsyncStateMachine(typeof(_003CGetProxyAssemblies_003Ed__a))]
	[DebuggerStepThrough]
	private static Task<IEnumerable<string>> GetProxyAssemblies(StorageFile file)
	{
		//IL_000a: Unknown result type (might be due to invalid IL or missing references)
		//IL_000f: Unknown result type (might be due to invalid IL or missing references)
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0023: Unknown result type (might be due to invalid IL or missing references)
		_003CGetProxyAssemblies_003Ed__a _003CGetProxyAssemblies_003Ed__a2 = default(_003CGetProxyAssemblies_003Ed__a);
		_003CGetProxyAssemblies_003Ed__a2.file = file;
		_003CGetProxyAssemblies_003Ed__a2._003C_003Et__builder = AsyncTaskMethodBuilder<IEnumerable<string>>.Create();
		_003CGetProxyAssemblies_003Ed__a2._003C_003E1__state = -1;
		AsyncTaskMethodBuilder<IEnumerable<string>> val = _003CGetProxyAssemblies_003Ed__a2._003C_003Et__builder;
		val.Start<_003CGetProxyAssemblies_003Ed__a>(ref _003CGetProxyAssemblies_003Ed__a2);
		return _003CGetProxyAssemblies_003Ed__a2._003C_003Et__builder.Task;
	}
}
