using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.FeedCache;

[DataContract(Name = "LE", Namespace = "http://Microsoft/Office/Server/FeedCache")]
internal class LMTEntry : IComparable
{
	internal class SortDescending : IComparer<Microsoft.Office.Server.FeedCache.LMTEntry>
	{
		int IComparer<Microsoft.Office.Server.FeedCache.LMTEntry>.Compare(Microsoft.Office.Server.FeedCache.LMTEntry entryA, Microsoft.Office.Server.FeedCache.LMTEntry entryB)
		{
			if (entryA == null)
			{
				return 1;
			}
			return entryB?.LastModifiedUtcTime.CompareTo(entryA.LastModifiedUtcTime) ?? (-1);
		}
	}

	private static int SerializationDataLength = 26;

	internal DateTime LastModifiedUtcTime { get; set; }

	internal DateTime? RemoteQueryUtcTime { get; set; }

	[DataMember(Name = "b", EmitDefaultValue = false)]
	internal ulong ActivityBitmask { get; set; }

	[DataMember(Name = "c", EmitDefaultValue = false)]
	internal ushort EntryCount { get; set; }

	internal string AssociatedFeedCacheEntityIdentifier { get; set; }

	[DataMember(Name = "t", EmitDefaultValue = false)]
	private long LastModifiedUtcTimeTicks
	{
		get
		{
			return LastModifiedUtcTime.ToBinary();
		}
		set
		{
			LastModifiedUtcTime = DateTime.FromBinary(value);
		}
	}

	[DataMember(Name = "r", EmitDefaultValue = false)]
	private long RemoteQueryUtcTimeTicks
	{
		get
		{
			if (RemoteQueryUtcTime.HasValue)
			{
				return RemoteQueryUtcTime.Value.ToBinary();
			}
			return 0L;
		}
		set
		{
			if (value == 0)
			{
				RemoteQueryUtcTime = null;
			}
			else
			{
				RemoteQueryUtcTime = DateTime.FromBinary(value);
			}
		}
	}

	internal LMTEntry(DateTime modifiedUtcTime)
		: this(modifiedUtcTime, null)
	{
	}

	internal LMTEntry(DateTime modifiedUtcTime, DateTime? remoteQueryUtcTime)
	{
		LastModifiedUtcTime = modifiedUtcTime;
		ActivityBitmask = (ulong)((modifiedUtcTime > DateTime.MinValue) ? 1 : 0);
		RemoteQueryUtcTime = remoteQueryUtcTime;
	}

	private LMTEntry(long modifiedUtcTimeTicks, long remoteQueryUtcTimeTicks, ulong activityBitmask, ushort entryCount)
	{
		LastModifiedUtcTimeTicks = modifiedUtcTimeTicks;
		ActivityBitmask = activityBitmask;
		RemoteQueryUtcTimeTicks = remoteQueryUtcTimeTicks;
		EntryCount = entryCount;
	}

	internal byte[] Serialze()
	{
		byte[] array = new byte[SerializationDataLength];
		int num = 0;
		Buffer.BlockCopy(BitConverter.GetBytes(LastModifiedUtcTimeTicks), 0, array, 0, 8);
		checked
		{
			num += 8;
			Buffer.BlockCopy(BitConverter.GetBytes(RemoteQueryUtcTimeTicks), 0, array, num, 8);
			num += 8;
			Buffer.BlockCopy(BitConverter.GetBytes(ActivityBitmask), 0, array, num, 8);
			num += 8;
			Buffer.BlockCopy(BitConverter.GetBytes(EntryCount), 0, array, num, 2);
			return array;
		}
	}

	internal static Microsoft.Office.Server.FeedCache.LMTEntry Deserialize(byte[] serializedData)
	{
		if (serializedData == null)
		{
			throw new ArgumentNullException("serializedData");
		}
		if (serializedData.Length < SerializationDataLength)
		{
			throw new ArgumentException(string.Empty, "serializedData");
		}
		int num = 0;
		long modifiedUtcTimeTicks = BitConverter.ToInt64(serializedData, num);
		checked
		{
			num += 8;
			long remoteQueryUtcTimeTicks = BitConverter.ToInt64(serializedData, num);
			num += 8;
			ulong activityBitmask = BitConverter.ToUInt64(serializedData, num);
			num += 8;
			ushort entryCount = BitConverter.ToUInt16(serializedData, num);
			return new Microsoft.Office.Server.FeedCache.LMTEntry(modifiedUtcTimeTicks, remoteQueryUtcTimeTicks, activityBitmask, entryCount);
		}
	}

	internal static Microsoft.Office.Server.FeedCache.LMTEntry TryDeserialize(object serializedObject)
	{
		if (!(serializedObject is byte[] array) || array.Length < SerializationDataLength)
		{
			return null;
		}
		try
		{
			return Deserialize(array);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2123648u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "LMTEntry.TryDeserialize() - Unexpected exception while trying to deserialize an LMT entry: {0}", ex);
			return null;
		}
	}

	int IComparable.CompareTo(object obj)
	{
		if (!(obj is Microsoft.Office.Server.FeedCache.LMTEntry lMTEntry))
		{
			return 1;
		}
		return LastModifiedUtcTime.CompareTo(lMTEntry.LastModifiedUtcTime);
	}
}
