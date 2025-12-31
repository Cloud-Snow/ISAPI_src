using System;
using System.Collections.Generic;
using System.Globalization;
using Cobalt;
using Cobalt.AllMetrics;
using Cobalt.BinarySerialization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.DistributedCaching;

namespace Microsoft.SharePoint.Utilities;

internal class StsBouncerState
{
	internal class StsBouncerSlot : IEquatable<StsBouncerSlot>
	{
		public ulong MrtId { get; set; }

		public long SlotAllocationTickTime { get; set; }

		public StsBouncerSlot(ulong mrtIdNew)
		{
			MrtId = mrtIdNew;
			SlotAllocationTickTime = DateTime.UtcNow.Ticks;
		}

		public StsBouncerSlot(ulong mrtIdNew, long slotAllocationTime)
		{
			MrtId = mrtIdNew;
			SlotAllocationTickTime = slotAllocationTime;
		}

		public bool Equals(StsBouncerSlot bouncerSlotOther)
		{
			return bouncerSlotOther.MrtId == MrtId;
		}
	}

	internal class StsBouncerWatchEntry : IEquatable<StsBouncerWatchEntry>
	{
		public long TimeOfWatchStart { get; set; }

		public long TimeOfLastUpdate { get; set; }

		public long TimeOfLastRequest { get; set; }

		public string Key { get; set; }

		public long KnowledgeTimestamp { get; set; }

		public long SyncCount { get; set; }

		public long SyncAttemptCount { get; set; }

		public StsBouncerWatchEntry(string key, long knowledgeTimestamp)
		{
			long ticks = DateTime.UtcNow.Ticks;
			InitEntryState(ticks, ticks, ticks, key, knowledgeTimestamp, 1L, 1L);
		}

		private void InitEntryState(long timeOfWatchStart, long timeOfLastUpdate, long timeOfLastRequest, string key, long knowledgeTimestamp, long syncCount, long syncAttemptCount)
		{
			TimeOfWatchStart = timeOfWatchStart;
			TimeOfLastUpdate = timeOfLastUpdate;
			TimeOfLastRequest = timeOfLastRequest;
			Key = key;
			KnowledgeTimestamp = knowledgeTimestamp;
			SyncCount = syncCount;
			SyncAttemptCount = syncAttemptCount;
		}

		public StsBouncerWatchEntry(long timeOfWatchStart, long timeOfLastUpdate, long timeOfLastRequest, string key, long knowledgeTimestamp, long syncCount, long syncAttemptCount)
		{
			InitEntryState(timeOfWatchStart, timeOfLastUpdate, timeOfLastRequest, key, knowledgeTimestamp, syncCount, syncAttemptCount);
		}

		public bool Equals(StsBouncerWatchEntry bouncerWatchEntryOther)
		{
			if (bouncerWatchEntryOther.Key == Key)
			{
				return bouncerWatchEntryOther.KnowledgeTimestamp == KnowledgeTimestamp;
			}
			return false;
		}
	}

	[SerializationElement("StsBouncer")]
	private class StsBouncerStateElement : SerializationElementBaseX<StsBouncerStateElement>
	{
		public override void BinaryWriteElementData(CobaltBinaryWriter writer)
		{
		}

		protected override void ReadItemGroup(CobaltBinaryReader reader, int groupId, long positionEndOfAttributeGroup)
		{
		}
	}

	[SerializationElement("StsBouncerSlots")]
	private class StsBouncerSlotsElement : SerializationElementBaseX<StsBouncerSlotsElement>
	{
		public override void BinaryWriteElementData(CobaltBinaryWriter writer)
		{
		}

		protected override void ReadItemGroup(CobaltBinaryReader reader, int groupId, long positionEndOfAttributeGroup)
		{
		}
	}

	[SerializationElement("StsBouncerSlot")]
	private class StsBouncerSlotElement : SerializationElementBaseX<StsBouncerSlotElement>
	{
		[SerializationAttribute(0)]
		public ulong MrtId { get; set; }

		[SerializationAttribute(0)]
		public ulong SlotAllocationTickTime { get; set; }

		public override void BinaryWriteElementData(CobaltBinaryWriter writer)
		{
			SerializationHeaderFooters.WriteItemGroupId(writer, 0, SizeItemGroup());
			Primitives.WriteUInt(writer, MrtId);
			Primitives.WriteUInt(writer, SlotAllocationTickTime);
		}

		private ulong SizeItemGroup()
		{
			ulong num = 0uL;
			num += Primitives.SerializedSizeOfUInt(MrtId);
			return num + Primitives.SerializedSizeOfUInt(SlotAllocationTickTime);
		}

		protected override void ReadItemGroup(CobaltBinaryReader reader, int groupId, long positionEndOfAttributeGroup)
		{
			if (groupId == 0 && reader.Position < positionEndOfAttributeGroup)
			{
				MrtId = Primitives.ReadUInt(reader);
				if (reader.Position < positionEndOfAttributeGroup)
				{
					SlotAllocationTickTime = Primitives.ReadUInt(reader);
				}
			}
		}
	}

	[SerializationElement("StsBouncerWatchList")]
	private class StsBouncerWatchListElement : SerializationElementBaseX<StsBouncerWatchListElement>
	{
		public override void BinaryWriteElementData(CobaltBinaryWriter writer)
		{
		}

		protected override void ReadItemGroup(CobaltBinaryReader reader, int groupId, long positionEndOfAttributeGroup)
		{
		}
	}

	[SerializationElement("StsBouncerWatchEntry")]
	private class StsBouncerWatchEntryElement : SerializationElementBaseX<StsBouncerWatchEntryElement>
	{
		[SerializationAttribute(0)]
		public ulong TimeOfWatchStart { get; set; }

		[SerializationAttribute(0)]
		public ulong TimeOfLastUpdate { get; set; }

		[SerializationAttribute(0)]
		public ulong TimeOfLastRequest { get; set; }

		[SerializationAttribute(0)]
		public string Key { get; set; }

		[SerializationAttribute(0)]
		public ulong KnowledgeTimestamp { get; set; }

		[SerializationAttribute(0)]
		public ulong SyncCount { get; set; }

		[SerializationAttribute(0)]
		public ulong SyncAttemptCount { get; set; }

		public override void BinaryWriteElementData(CobaltBinaryWriter writer)
		{
			SerializationHeaderFooters.WriteItemGroupId(writer, 0, SizeItemGroup());
			Primitives.WriteUInt(writer, TimeOfWatchStart);
			Primitives.WriteUInt(writer, TimeOfLastUpdate);
			Primitives.WriteUInt(writer, TimeOfLastRequest);
			Primitives.WriteString(writer, Key);
			Primitives.WriteUInt(writer, KnowledgeTimestamp);
			Primitives.WriteUInt(writer, SyncCount);
			Primitives.WriteUInt(writer, SyncAttemptCount);
		}

		private ulong SizeItemGroup()
		{
			ulong num = 0uL;
			num += Primitives.SerializedSizeOfUInt(TimeOfWatchStart);
			num += Primitives.SerializedSizeOfUInt(TimeOfLastUpdate);
			num += Primitives.SerializedSizeOfUInt(TimeOfLastRequest);
			num += Primitives.SerializedSizeOfString(Key);
			num += Primitives.SerializedSizeOfUInt(KnowledgeTimestamp);
			num += Primitives.SerializedSizeOfUInt(SyncCount);
			return num + Primitives.SerializedSizeOfUInt(SyncAttemptCount);
		}

		protected override void ReadItemGroup(CobaltBinaryReader reader, int groupId, long positionEndOfAttributeGroup)
		{
			if (groupId != 0 || reader.Position >= positionEndOfAttributeGroup)
			{
				return;
			}
			TimeOfWatchStart = Primitives.ReadUInt(reader);
			if (reader.Position >= positionEndOfAttributeGroup)
			{
				return;
			}
			TimeOfLastUpdate = Primitives.ReadUInt(reader);
			if (reader.Position >= positionEndOfAttributeGroup)
			{
				return;
			}
			TimeOfLastRequest = Primitives.ReadUInt(reader);
			if (reader.Position >= positionEndOfAttributeGroup)
			{
				return;
			}
			Key = Primitives.ReadString(reader);
			if (reader.Position >= positionEndOfAttributeGroup)
			{
				return;
			}
			KnowledgeTimestamp = Primitives.ReadUInt(reader);
			if (reader.Position < positionEndOfAttributeGroup)
			{
				SyncCount = Primitives.ReadUInt(reader);
				if (reader.Position < positionEndOfAttributeGroup)
				{
					SyncAttemptCount = Primitives.ReadUInt(reader);
				}
			}
		}
	}

	[SerializationElement("StsBouncerTimeout")]
	private class StsBouncerTimeoutElement : SerializationElementBaseX<StsBouncerTimeoutElement>
	{
		[SerializationAttribute(0)]
		public ulong TickTimeOfLastBouncableMrt { get; set; }

		public override void BinaryWriteElementData(CobaltBinaryWriter writer)
		{
			SerializationHeaderFooters.WriteItemGroupId(writer, 0, SizeItemGroup());
			Primitives.WriteUInt(writer, TickTimeOfLastBouncableMrt);
		}

		private ulong SizeItemGroup()
		{
			ulong num = 0uL;
			return num + Primitives.SerializedSizeOfUInt(TickTimeOfLastBouncableMrt);
		}

		protected override void ReadItemGroup(CobaltBinaryReader reader, int groupId, long positionEndOfAttributeGroup)
		{
			if (groupId == 0 && reader.Position < positionEndOfAttributeGroup)
			{
				TickTimeOfLastBouncableMrt = Primitives.ReadUInt(reader);
			}
		}
	}

	private CobaltVelocityCaches.SPBouncerStateCache m_cache;

	private static readonly object s_lock = new object();

	private string m_key;

	private SPDataCacheItemVersion m_oldVersion;

	private List<StsBouncerSlot> m_bouncerSlotList;

	private List<StsBouncerWatchEntry> m_bouncerWatchList;

	private long m_TickTimeOfLastBouncableMrt;

	private ulong m_testOption;

	private static readonly IdNamespace IdNamespace = new IdNamespace
	{
		{
			typeof(StsBouncerStateElement),
			1
		},
		{
			typeof(StsBouncerSlotsElement),
			2
		},
		{
			typeof(StsBouncerSlotElement),
			3
		},
		{
			typeof(StsBouncerTimeoutElement),
			4
		},
		{
			typeof(StsBouncerWatchListElement),
			5
		},
		{
			typeof(StsBouncerWatchEntryElement),
			6
		}
	};

	private long BouncerAuthTimeOutInTicks
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 600000000L;
			}
			return 36000000000L;
		}
	}

	private long BouncerWatchListEntryTimeoutInTicks
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 600000000L;
			}
			return 144000000000L;
		}
	}

	private long BouncerStateTimeoutInTicks
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 600000000L;
			}
			return 36000000000L;
		}
	}

	private long BouncerSlots
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 3L;
			}
			return 5L;
		}
	}

	private long LoopSyncOldKnowledgeAgeTimeSpanInTicks
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 300000000L;
			}
			return 936000000000L;
		}
	}

	private long WatchListSyncCountTrigger
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 1L;
			}
			return 2L;
		}
	}

	private long WatchListLongIntervalSyncTimeSpanInTicks
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 1800000000L;
			}
			return 864000000000L;
		}
	}

	private long WatchListShortIntervalSyncTimeSpanInTicks
	{
		get
		{
			if ((m_testOption & 1) != 0)
			{
				return 600000000L;
			}
			return 144000000000L;
		}
	}

	public StsBouncerState(string key, ulong testOptions)
	{
		try
		{
			m_key = key;
			m_testOption = testOptions;
			m_bouncerSlotList = new List<StsBouncerSlot>();
			m_bouncerWatchList = new List<StsBouncerWatchEntry>();
			m_cache = AsyncSingletonWrapper<CobaltVelocityCaches.SPBouncerStateCache>.Singleton;
			if (m_cache != null)
			{
				GetBouncerStateFromCache(isRefetchDueToCoherencyFailure: false);
				return;
			}
			ULS.SendTraceTag(6940434u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Initial State Read Failed.");
			m_TickTimeOfLastBouncableMrt = 0L;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(6940435u, ULSCat.msoulscat_WSS_Cobalt, ex);
			ULS.SendTraceTag(6940436u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Initial State Read Failed.");
			m_TickTimeOfLastBouncableMrt = 0L;
		}
	}

	public static ulong BouncerTriggerByteCount(ulong testOption)
	{
		if ((testOption & 1) != 0)
		{
			return 20971520uL;
		}
		return 31457280uL;
	}

	public static long BouncerRefreshTimeInTicks(ulong testOption)
	{
		if ((testOption & 1) != 0)
		{
			return 450000000L;
		}
		return 27000000000L;
	}

	public bool BouncingActive()
	{
		return m_TickTimeOfLastBouncableMrt != 0;
	}

	internal void ActivateBouncing()
	{
		if (!BouncingActive())
		{
			m_TickTimeOfLastBouncableMrt = DateTime.UtcNow.Ticks;
			PushBouncerStateToCache();
		}
	}

	public bool RegisterMrtStart(ulong mrtId, string userId, UserAgent userAgent, long knowledgeTimestamp, bool isLiveSyncRequest, out ThrotReason throtReason)
	{
		throtReason = ThrotReason.None;
		for (int i = 0; i < 2; i++)
		{
			bool bouncerStateNeedsUpdate = false;
			bool flag = true;
			if (!isLiveSyncRequest && IsSlotAvailable() && !UpdateAndCheckWatchList(userId, userAgent, knowledgeTimestamp, out bouncerStateNeedsUpdate))
			{
				flag = false;
				throtReason = ((knowledgeTimestamp == 0) ? ThrotReason.LSNoK : ThrotReason.LSOldK);
			}
			else if (!TakeSlot(mrtId))
			{
				flag = false;
				throtReason = ThrotReason.NoBSlot;
			}
			if (flag && !BouncingActive())
			{
				m_TickTimeOfLastBouncableMrt = DateTime.UtcNow.Ticks;
			}
			if (!flag && !bouncerStateNeedsUpdate)
			{
				return false;
			}
			if (PushBouncerStateToCache())
			{
				return flag;
			}
			if (!GetBouncerStateFromCache(isRefetchDueToCoherencyFailure: true))
			{
				return false;
			}
		}
		return false;
	}

	public bool RefreshMrtEntry(ulong mrtId)
	{
		if (!TakeSlot(mrtId))
		{
			return false;
		}
		if (PushBouncerStateToCache())
		{
			return true;
		}
		return false;
	}

	public bool RegisterMrtFinish(ulong mrtId, ulong byteCountDownloaded)
	{
		for (int i = 0; i < 2; i++)
		{
			if (byteCountDownloaded > BouncerTriggerByteCount(m_testOption))
			{
				m_TickTimeOfLastBouncableMrt = DateTime.UtcNow.Ticks;
				ULS.SendTraceTag(6940437u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: life extended due to MrtId {0} Querying {1} total bytes.", mrtId, byteCountDownloaded);
			}
			if (!ReleaseSlot(mrtId))
			{
				return false;
			}
			if (PushBouncerStateToCache())
			{
				return true;
			}
			if (!GetBouncerStateFromCache(isRefetchDueToCoherencyFailure: true))
			{
				return false;
			}
		}
		return false;
	}

	internal bool GetBouncerStateFromCache(bool isRefetchDueToCoherencyFailure)
	{
		if (m_cache == null)
		{
			return false;
		}
		for (int i = 0; i < ((!isRefetchDueToCoherencyFailure) ? 1 : 2); i++)
		{
			m_TickTimeOfLastBouncableMrt = 0L;
			m_bouncerSlotList.Clear();
			m_bouncerWatchList.Clear();
			try
			{
				m_oldVersion = null;
				object obj = m_cache.GetObject(m_key, out m_oldVersion);
				if (obj is Atom data)
				{
					Deserialize(data);
					if (m_TickTimeOfLastBouncableMrt == 0)
					{
						ULS.SendTraceTag(6940438u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: state deleted from cache due to timeout.");
						m_cache.Remove(m_key);
						m_oldVersion = null;
					}
					else
					{
						ULS.SendTraceTag(6940439u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: GetBouncerStateFromCache Found state with {0} slots of {1} in use. Bouncer Last Bounceable Request {2}", m_bouncerSlotList.Count, BouncerSlots, new DateTime(m_TickTimeOfLastBouncableMrt).ToLocalTime());
						int num = 1;
						foreach (StsBouncerSlot bouncerSlot in m_bouncerSlotList)
						{
							ULS.SendTraceTag(6940440u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Slot {0} MrtId {1}, Alloc Time {2}", num++, bouncerSlot.MrtId, new DateTime(bouncerSlot.SlotAllocationTickTime).ToLocalTime());
						}
					}
				}
				else
				{
					ULS.SendTraceTag(6940441u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: GetBouncerStateFromCache found no bouncer state");
				}
				return true;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6940442u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: GetBouncerStateFromCache Threw {0} on attempt {1}", ex, i + 1);
			}
		}
		return false;
	}

	internal bool PushBouncerStateToCache()
	{
		if (m_cache == null)
		{
			return false;
		}
		try
		{
			Atom value = Serialize();
			if (m_oldVersion != null)
			{
				if ((m_oldVersion = m_cache.Put(m_key, value, m_oldVersion)) != null)
				{
					ULS.SendTraceTag(6940443u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: PushBouncerStateToCache Updated Bouncer State");
					return true;
				}
			}
			else if ((m_oldVersion = m_cache.Add(m_key, value)) != null)
			{
				ULS.SendTraceTag(6940444u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: PushBouncerStateToCache Created Bouncer State");
				return true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6940445u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: PushBouncerStateToCache Threw {0}", ex);
		}
		return false;
	}

	internal bool TakeSlot(ulong mrtId)
	{
		ReleaseSlot(mrtId);
		if (!IsSlotAvailable())
		{
			return false;
		}
		StsBouncerSlot item = new StsBouncerSlot(mrtId);
		m_bouncerSlotList.Add(item);
		return true;
	}

	internal bool IsSlotAvailable()
	{
		return m_bouncerSlotList.Count < BouncerSlots;
	}

	internal bool ReleaseSlot(ulong mrtIdRelease)
	{
		StsBouncerSlot item = new StsBouncerSlot(mrtIdRelease);
		bool result = false;
		while (m_bouncerSlotList.Remove(item))
		{
			result = true;
		}
		return result;
	}

	internal bool UpdateAndCheckWatchList(string userId, UserAgent userAgent, long knowledgeTimestamp, out bool bouncerStateNeedsUpdate)
	{
		long ticks = DateTime.UtcNow.Ticks;
		bouncerStateNeedsUpdate = false;
		if (knowledgeTimestamp + LoopSyncOldKnowledgeAgeTimeSpanInTicks > ticks)
		{
			return true;
		}
		m_TickTimeOfLastBouncableMrt = ticks;
		bouncerStateNeedsUpdate = true;
		string key = string.Format(CultureInfo.InvariantCulture, "{0}:{1}:{2}", new object[3] { userId, userAgent.Client, userAgent.Platform });
		StsBouncerWatchEntry stsBouncerWatchEntry = m_bouncerWatchList.Find((StsBouncerWatchEntry stsBouncerWatchEntry2) => stsBouncerWatchEntry2.KnowledgeTimestamp == knowledgeTimestamp && stsBouncerWatchEntry2.Key == key);
		if (stsBouncerWatchEntry == null)
		{
			if (m_bouncerWatchList.Count < 100)
			{
				m_bouncerWatchList.Add(new StsBouncerWatchEntry(key, knowledgeTimestamp));
				ULS.SendTraceTag(6940446u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer WatchList: adding tracking for {0} with K timestamp {1}.", key, new DateTime(knowledgeTimestamp).ToLocalTime());
			}
			else
			{
				ULS.SendTraceTag(6940447u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer WatchList: list full (100 entries), skipping tracking for {0} with K timestamp {1}.", key, new DateTime(knowledgeTimestamp).ToLocalTime());
			}
			return true;
		}
		stsBouncerWatchEntry.SyncAttemptCount++;
		stsBouncerWatchEntry.TimeOfLastUpdate = ticks;
		bool flag = AllowRequest(stsBouncerWatchEntry, ticks);
		if (flag)
		{
			stsBouncerWatchEntry.SyncCount++;
			stsBouncerWatchEntry.TimeOfLastRequest = ticks;
		}
		else
		{
			ULS.SendTraceTag(6940448u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer WatchList: rejecting request for {0} with K timestamp {1} Attempts:{2} Allowed:{3} StartMon:{4} LastUpdate:{5} LastSync:{6}", stsBouncerWatchEntry.Key, new DateTime(stsBouncerWatchEntry.KnowledgeTimestamp).ToLocalTime(), stsBouncerWatchEntry.SyncAttemptCount, stsBouncerWatchEntry.SyncCount, new DateTime(stsBouncerWatchEntry.TimeOfWatchStart).ToLocalTime(), new DateTime(stsBouncerWatchEntry.TimeOfLastUpdate).ToLocalTime(), new DateTime(stsBouncerWatchEntry.TimeOfLastRequest).ToLocalTime());
		}
		ULS.SendTraceTag(6940449u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.VerboseEx, "Bouncer WatchList: updating tracking for {0} with K timestamp {1}. Attempts:{2} Allowed:{3} StartMon:{4} LastUpdate:{5} LastSync:{6}", stsBouncerWatchEntry.Key, new DateTime(stsBouncerWatchEntry.KnowledgeTimestamp).ToLocalTime(), stsBouncerWatchEntry.SyncAttemptCount, stsBouncerWatchEntry.SyncCount, new DateTime(stsBouncerWatchEntry.TimeOfWatchStart).ToLocalTime(), new DateTime(stsBouncerWatchEntry.TimeOfLastUpdate).ToLocalTime(), new DateTime(stsBouncerWatchEntry.TimeOfLastRequest).ToLocalTime());
		return flag;
	}

	private bool AllowRequest(StsBouncerWatchEntry watchEntry, long utcNowInTicks)
	{
		if (watchEntry.SyncCount < WatchListSyncCountTrigger)
		{
			return true;
		}
		TimeSpan timeSpan = TimeSpan.FromTicks(Math.Max(0L, utcNowInTicks - watchEntry.TimeOfWatchStart));
		TimeSpan timeSpan2 = TimeSpan.FromTicks(Math.Max(0L, utcNowInTicks - watchEntry.TimeOfLastRequest));
		if (timeSpan.Ticks < WatchListLongIntervalSyncTimeSpanInTicks && timeSpan2.Ticks >= WatchListShortIntervalSyncTimeSpanInTicks)
		{
			return true;
		}
		if (timeSpan2.Ticks > WatchListLongIntervalSyncTimeSpanInTicks)
		{
			return true;
		}
		return false;
	}

	public Atom Serialize()
	{
		AtomBuilder atomBuilder = new AtomBuilder();
		SerializationWriter serializationWriter = new SerializationWriter(atomBuilder);
		using (new PushIdNamespace(IdNamespace))
		{
			StsBouncerStateElement element = new StsBouncerStateElement();
			serializationWriter.WriteStart(element);
			StsBouncerSlotsElement element2 = new StsBouncerSlotsElement();
			serializationWriter.WriteStart(element2);
			foreach (StsBouncerSlot bouncerSlot in m_bouncerSlotList)
			{
				serializationWriter.Write(new StsBouncerSlotElement
				{
					MrtId = bouncerSlot.MrtId,
					SlotAllocationTickTime = (ulong)bouncerSlot.SlotAllocationTickTime
				});
			}
			serializationWriter.WriteEnd(element2);
			if (m_bouncerWatchList.Count != 0)
			{
				StsBouncerWatchListElement element3 = new StsBouncerWatchListElement();
				serializationWriter.WriteStart(element3);
				foreach (StsBouncerWatchEntry bouncerWatch in m_bouncerWatchList)
				{
					serializationWriter.Write(new StsBouncerWatchEntryElement
					{
						TimeOfWatchStart = (ulong)bouncerWatch.TimeOfWatchStart,
						TimeOfLastUpdate = (ulong)bouncerWatch.TimeOfLastUpdate,
						TimeOfLastRequest = (ulong)bouncerWatch.TimeOfLastRequest,
						Key = bouncerWatch.Key,
						KnowledgeTimestamp = (ulong)bouncerWatch.KnowledgeTimestamp,
						SyncCount = (ulong)bouncerWatch.SyncCount,
						SyncAttemptCount = (ulong)bouncerWatch.SyncAttemptCount
					});
				}
				serializationWriter.WriteEnd(element3);
			}
			serializationWriter.Write(new StsBouncerTimeoutElement
			{
				TickTimeOfLastBouncableMrt = (ulong)m_TickTimeOfLastBouncableMrt
			});
			serializationWriter.WriteEnd(element);
			serializationWriter.Flush();
		}
		return atomBuilder.FinishBuild();
	}

	public void Deserialize(Atom data)
	{
		try
		{
			long ticks = DateTime.UtcNow.Ticks;
			using (new PushIdNamespace(IdNamespace))
			{
				StsBouncerStateElement stsBouncerStateElement = Serialization.ReadElement<StsBouncerStateElement>(data, 0uL);
				foreach (SerializationElement child in stsBouncerStateElement.Children)
				{
					if (child is StsBouncerSlotsElement stsBouncerSlotsElement)
					{
						foreach (SerializationElement child2 in stsBouncerSlotsElement.Children)
						{
							if (child2 is StsBouncerSlotElement stsBouncerSlotElement)
							{
								long slotAllocationTickTime = (long)stsBouncerSlotElement.SlotAllocationTickTime;
								if (slotAllocationTickTime >= DateTime.MinValue.Ticks && slotAllocationTickTime < DateTime.MaxValue.Ticks && slotAllocationTickTime + BouncerAuthTimeOutInTicks > ticks)
								{
									m_bouncerSlotList.Add(new StsBouncerSlot(stsBouncerSlotElement.MrtId, slotAllocationTickTime));
									continue;
								}
								ULS.SendTraceTag(6940450u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: slot for MrtId {0} ignored due to timeout.", stsBouncerSlotElement.MrtId);
							}
						}
					}
					if (child is StsBouncerWatchListElement stsBouncerWatchListElement)
					{
						foreach (SerializationElement child3 in stsBouncerWatchListElement.Children)
						{
							if (child3 is StsBouncerWatchEntryElement stsBouncerWatchEntryElement)
							{
								long timeOfLastUpdate = (long)stsBouncerWatchEntryElement.TimeOfLastUpdate;
								if (timeOfLastUpdate >= DateTime.MinValue.Ticks && timeOfLastUpdate < DateTime.MaxValue.Ticks && timeOfLastUpdate + BouncerWatchListEntryTimeoutInTicks > ticks)
								{
									m_bouncerWatchList.Add(new StsBouncerWatchEntry((long)stsBouncerWatchEntryElement.TimeOfWatchStart, (long)stsBouncerWatchEntryElement.TimeOfLastUpdate, (long)stsBouncerWatchEntryElement.TimeOfLastRequest, stsBouncerWatchEntryElement.Key, (long)stsBouncerWatchEntryElement.KnowledgeTimestamp, (long)stsBouncerWatchEntryElement.SyncCount, (long)stsBouncerWatchEntryElement.SyncAttemptCount));
									continue;
								}
								ULS.SendTraceTag(6940451u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer Watch List: slot for Key {0} ignored due to timeout.", stsBouncerWatchEntryElement.Key);
							}
						}
					}
					if (child is StsBouncerTimeoutElement stsBouncerTimeoutElement)
					{
						long tickTimeOfLastBouncableMrt = (long)stsBouncerTimeoutElement.TickTimeOfLastBouncableMrt;
						if (tickTimeOfLastBouncableMrt >= DateTime.MinValue.Ticks && tickTimeOfLastBouncableMrt < DateTime.MaxValue.Ticks && tickTimeOfLastBouncableMrt + BouncerStateTimeoutInTicks > ticks)
						{
							m_TickTimeOfLastBouncableMrt = tickTimeOfLastBouncableMrt;
						}
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(6940480u, ULSCat.msoulscat_WSS_Cobalt, ex);
		}
	}

	internal static void CheckBouncer(SPFile spFile, QueryChangesRequest requestAsQuery, QueryTelemetry queryTelemetry, CellRequestConciseLoggingMetrics conciseMetrics, QueryChangesRequest internalQuery, bool wasFFD, string resourceTrackingKey, ulong cbHostBlobReadPreCharge, ulong currentFileSize)
	{
		string key = spFile.UniqueId.ToString();
		UserAgent userAgent = requestAsQuery.RoundtripOptions.Option<CoreRoundtripOption>().Input.UserAgent;
		ulong dataElementQuotaInBytes = requestAsQuery.Input.DataElementQuotaInBytes;
		if (internalQuery.Output.IsPartialResult)
		{
			if (queryTelemetry.MrtId == 0)
			{
				long timeSignatureOfRequest = queryTelemetry.GetTimeSignatureOfRequest();
				queryTelemetry.StartMrtTracking();
				StsBouncerState stsBouncerState = new StsBouncerState(key, requestAsQuery.CoreRoundtripOption.Input.TestOption);
				if (stsBouncerState.BouncingActive())
				{
					bool flag = conciseMetrics != null && (requestAsQuery.WssCellRequestOption.Input.RequestPriority > 5 || requestAsQuery.CoreRoundtripOption.Input.RoundtripClientScenario.RequestSourceProp == RoundtripClientScenario.RequestSource.UserGenerated);
					if (!flag && CobaltThrottlingUtils.IsRequestO14ForegroundRequest(spFile, requestAsQuery) && userAgent.ClientBuildNumber.Build >= 7015 && (userAgent.Client == UserAgentClient.Known.Word || userAgent.Client == UserAgentClient.Known.Excel || userAgent.Client == UserAgentClient.Known.PowerPoint))
					{
						flag = true;
						ULS.SendTraceTag(6940481u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Request overridden as Live Sync Request->O14 Foreground Request detected for MrtId {0}", queryTelemetry.MrtId);
					}
					string userId;
					try
					{
						userId = spFile.Web.CurrentUser.LoginName;
					}
					catch
					{
						userId = "Unknown";
					}
					if (stsBouncerState.RegisterMrtStart(queryTelemetry.MrtId, userId, userAgent, timeSignatureOfRequest, flag, out var throtReason))
					{
						queryTelemetry.UpdateBouncerAuthTime();
						ULS.SendTraceTag(6940482u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer:  request authorized->slot available for MrtId {0}", queryTelemetry.MrtId);
					}
					else if (flag)
					{
						queryTelemetry.UpdateBouncerAuthTime();
						ULS.SendTraceTag(6940483u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: request authorized->live sync detected for MrtId {0}", queryTelemetry.MrtId);
					}
					else
					{
						internalQuery.ForceSetCompletedWithError(new Error(ErrorValue.StoreBusyRetryLater));
						queryTelemetry.EndMrtTracking();
						conciseMetrics.ThrottlingReason = throtReason;
						ULS.SendTraceTag(6940484u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer:  request rejected");
					}
				}
				else if (dataElementQuotaInBytes != 0 && cbHostBlobReadPreCharge < dataElementQuotaInBytes && currentFileSize / dataElementQuotaInBytes >= 2)
				{
					conciseMetrics.ThrottlingReason = CobaltThrottlingUtils.ThrottleRequestBasedOnSiteAndGlobalResourceTracking(spFile, resourceTrackingKey, requestAsQuery, 0uL, isPreCharge: false);
					if (conciseMetrics.ThrottlingReason != ThrotReason.None)
					{
						internalQuery.ForceSetCompletedWithError(new Error(ErrorValue.StoreBusyRetryLater));
						queryTelemetry.EndMrtTracking();
						ULS.SendTraceTag(6940485u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Throttler:  Mrt request rejected based on resource tracking:{0}.", conciseMetrics.ThrottlingReason);
					}
				}
				if (queryTelemetry.MrtId != 0)
				{
					if (conciseMetrics != null)
					{
						conciseMetrics.MrtId = queryTelemetry.MrtId;
					}
					queryTelemetry.UpdateTelemetry(requestAsQuery.CoreRoundtripOption.Input.TestOption);
					ULS.SendTraceTag(6940486u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.VerboseEx, "Starting Mrt for MrtId {0}", queryTelemetry.MrtId);
				}
				return;
			}
			queryTelemetry.UpdateTelemetry(requestAsQuery.CoreRoundtripOption.Input.TestOption);
			ulong requestCountInCurrentWindow = queryTelemetry.RequestCountInCurrentWindow;
			ulong num = BouncerTriggerByteCount(requestAsQuery.CoreRoundtripOption.Input.TestOption);
			if (queryTelemetry.BouncerAuthTime == 0 && requestCountInCurrentWindow != 0 && (requestCountInCurrentWindow - 1) * requestAsQuery.Input.DataElementQuotaInBytes <= num && requestCountInCurrentWindow * requestAsQuery.Input.DataElementQuotaInBytes > num)
			{
				StsBouncerState stsBouncerState2 = new StsBouncerState(key, requestAsQuery.CoreRoundtripOption.Input.TestOption);
				if (!stsBouncerState2.BouncingActive())
				{
					ULS.SendTraceTag(6940487u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Activating by MrtId {0} that hit threshold of {1}", queryTelemetry.MrtId, num);
					if (stsBouncerState2.RegisterMrtStart(queryTelemetry.MrtId, spFile.Web.CurrentUser.LoginName, userAgent, queryTelemetry.GetTimeSignatureOfRequest(), isLiveSyncRequest: true, out var _))
					{
						queryTelemetry.UpdateBouncerAuthTime();
					}
				}
				else
				{
					ThrotReason throtReason3;
					bool flag2 = stsBouncerState2.RegisterMrtStart(queryTelemetry.MrtId, spFile.Web.CurrentUser.LoginName, userAgent, queryTelemetry.GetTimeSignatureOfRequest(), isLiveSyncRequest: true, out throtReason3);
					ULS.SendTraceTag(6940488u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Mrt hit threshold but Bouncer already active.  Authorizing MrtId {0} slot taken={1} ", queryTelemetry.MrtId, flag2);
					queryTelemetry.UpdateBouncerAuthTime();
				}
			}
			if (queryTelemetry.BouncerAuthTime != 0 && DateTime.UtcNow.Ticks - queryTelemetry.BouncerAuthTime > BouncerRefreshTimeInTicks(requestAsQuery.CoreRoundtripOption.Input.TestOption))
			{
				StsBouncerState stsBouncerState3 = new StsBouncerState(key, requestAsQuery.CoreRoundtripOption.Input.TestOption);
				if (stsBouncerState3.RefreshMrtEntry(queryTelemetry.MrtId))
				{
					queryTelemetry.UpdateBouncerAuthTime();
					ULS.SendTraceTag(6940489u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: slot refreshed for MrtId {0}", queryTelemetry.MrtId);
				}
			}
			return;
		}
		if (queryTelemetry.MrtId != 0)
		{
			StsBouncerState stsBouncerState4 = new StsBouncerState(key, requestAsQuery.CoreRoundtripOption.Input.TestOption);
			if (stsBouncerState4.BouncingActive())
			{
				ULS.SendTraceTag(6940490u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Mrt Finished processing..");
				if (stsBouncerState4.RegisterMrtFinish(queryTelemetry.MrtId, queryTelemetry.RequestCountInCurrentWindow * requestAsQuery.Input.DataElementQuotaInBytes))
				{
					ULS.SendTraceTag(6940491u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Mrt Finished slot freed for MrtId {0}", queryTelemetry.MrtId);
				}
				else
				{
					ULS.SendTraceTag(6940492u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer: Mrt Finished no slot freed for MrtId {0}", queryTelemetry.MrtId);
				}
			}
			queryTelemetry.EndMrtTracking();
		}
		if (queryTelemetry.IsTightLoopingClient(requestAsQuery.CoreRoundtripOption.Input.TestOption))
		{
			internalQuery.ForceSetCompletedWithError(new Error(ErrorValue.BadKnowledge));
			if (conciseMetrics != null)
			{
				conciseMetrics.ThrottlingReason = ThrotReason.TLoop;
			}
			ULS.SendTraceTag(6940493u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Tight Loop Client detected against Default Partition, failing request with BadKnowledge");
		}
		conciseMetrics.WasPartialRequest = !wasFFD;
		queryTelemetry.UpdateTelemetry(requestAsQuery.CoreRoundtripOption.Input.TestOption);
	}
}
