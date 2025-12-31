using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Utilities;

internal class DelayedFileSystemWatcher : FileSystemWatcher
{
	internal struct ChangeParams
	{
		public object Source { get; set; }

		public FileSystemEventArgs FileSystemArgs { get; set; }
	}

	private ConcurrentDictionary<string, ChangeParams> Queue = new ConcurrentDictionary<string, ChangeParams>();

	private static bool s_SendOrderedNotifications;

	private static bool s_SendOrderedNotificationsInitialized;

	public TimeSpan RefreshFrequency { get; set; }

	private Thread EventProcessorThread { get; set; }

	private bool OrderedChanges { get; set; }

	private bool SendOrderedNotifications
	{
		get
		{
			if (!s_SendOrderedNotificationsInitialized)
			{
				s_SendOrderedNotifications = !File.Exists(System.IO.Path.Combine(SPAdministrationServiceUtilities.ConfigurationCacheDirectoryPath, "UnorderedNotifications.ini"));
				s_SendOrderedNotificationsInitialized = true;
			}
			return s_SendOrderedNotifications;
		}
	}

	public event FileSystemEventHandler ObjectChanged;

	public event FileSystemEventHandler ObjectChangesToOrder;

	public DelayedFileSystemWatcher(string path, bool orderedChanges)
		: this(path, null, orderedChanges)
	{
	}

	public DelayedFileSystemWatcher(string path)
		: this(path, null, orderedChanges: false)
	{
	}

	internal DelayedFileSystemWatcher(string path, List<WatcherChangeTypes> ignoredWatcherChangeTypes, bool orderedChanges)
	{
		ULS.SendTraceTag(4997475u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Creating new DelayedFileSystemWatcher on {0}", path);
		ULS.SendTraceTag(5306050u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Current app domain: {0} ({1})", AppDomain.CurrentDomain.FriendlyName, AppDomain.CurrentDomain.Id);
		base.NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite;
		RefreshFrequency = new TimeSpan(0, 0, 15);
		base.InternalBufferSize = 65536;
		base.Path = path;
		OrderedChanges = orderedChanges;
		if (ignoredWatcherChangeTypes == null || !ignoredWatcherChangeTypes.Contains(WatcherChangeTypes.Created))
		{
			base.Created += OnTouch;
		}
		if (ignoredWatcherChangeTypes == null || !ignoredWatcherChangeTypes.Contains(WatcherChangeTypes.Deleted))
		{
			base.Deleted += OnTouch;
		}
		if (ignoredWatcherChangeTypes == null || !ignoredWatcherChangeTypes.Contains(WatcherChangeTypes.Changed))
		{
			base.Changed += OnTouch;
		}
		if (ignoredWatcherChangeTypes == null || !ignoredWatcherChangeTypes.Contains(WatcherChangeTypes.Renamed))
		{
			base.Renamed += OnTouch;
		}
		EventProcessorThread = new Thread(ProcessQueuedOperations);
		EventProcessorThread.IsBackground = true;
		EventProcessorThread.Priority = ThreadPriority.Lowest;
		EventProcessorThread.Name = "SPFileSystemWatcher event processor";
		EventProcessorThread.Start();
		base.EnableRaisingEvents = true;
	}

	private void OnTouch(object source, FileSystemEventArgs e)
	{
		Queue[e.FullPath] = new ChangeParams
		{
			Source = source,
			FileSystemArgs = e
		};
	}

	protected virtual void OnPostQueueProcess()
	{
	}

	protected override void Dispose(bool disposing)
	{
		try
		{
			base.Dispose(disposing);
			if (EventProcessorThread != null)
			{
				EventProcessorThread.Abort();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5788254u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "DelayedFileSystemWatcher.Dispose failed with this exception.  This is probably fine since this function is usually only called when a process is ending or the config db object is updated. {0}", ex.ToString());
		}
	}

	private void ProcessQueuedOperations()
	{
		while (true)
		{
			if (Queue.Count > 0)
			{
				try
				{
					ULS.SendTraceTag(4997504u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "{0} file changes detected", Queue.Count);
					using (new SPMonitoredScope("Firing DelayedFileSystemWatcher notifications", TraceSeverity.Medium, new SPCPUCycleCounter(), new SPSqlQueryCounter()))
					{
						ConcurrentDictionary<string, ChangeParams> concurrentDictionary = Interlocked.Exchange(ref Queue, new ConcurrentDictionary<string, ChangeParams>());
						if (SendOrderedNotifications && OrderedChanges)
						{
							if (this.ObjectChangesToOrder != null)
							{
								this.ObjectChangesToOrder(concurrentDictionary, null);
							}
						}
						else
						{
							foreach (KeyValuePair<string, ChangeParams> item in concurrentDictionary)
							{
								if (this.ObjectChanged != null)
								{
									this.ObjectChanged(item.Value.Source, item.Value.FileSystemArgs);
								}
							}
						}
					}
					OnPostQueueProcess();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(4997505u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Background file change notifications failed. {0}", ex.ToString());
				}
			}
			Thread.Sleep(RefreshFrequency);
		}
	}
}
