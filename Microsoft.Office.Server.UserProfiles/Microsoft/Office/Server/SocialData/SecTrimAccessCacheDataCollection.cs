using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.SocialData;

[DataContract(Name = "ADC", Namespace = "http://Microsoft/Office/Server/SocialData")]
internal sealed class SecTrimAccessCacheDataCollection : IEnumerable<SecTrimAccessCacheData>, IEnumerable
{
	private bool m_Throttled;

	internal string CacheKey { get; set; }

	internal bool ThrottledState
	{
		get
		{
			return m_Throttled;
		}
		set
		{
			m_Throttled = value;
		}
	}

	[DataMember(Name = "C", EmitDefaultValue = false, Order = 1)]
	internal List<SecTrimAccessCacheData> CacheDataItems { get; set; }

	[DataMember(Name = "T", Order = 2)]
	internal DateTime ContainerModifiedUtcTime { get; set; }

	[DataMember(Name = "S", Order = 3)]
	internal int intThrottledState
	{
		get
		{
			if (m_Throttled)
			{
				return 1;
			}
			return 0;
		}
		set
		{
			if (value == 1)
			{
				m_Throttled = true;
			}
			else
			{
				m_Throttled = false;
			}
		}
	}

	[DataMember(Name = "U", Order = 4)]
	internal DateTime ThrottledUtcTime { get; set; }

	internal int Count => CacheDataItems.Count;

	public ExtensionDataObject ExtensionData { get; set; }

	internal SecTrimAccessCacheDataCollection(string Key)
	{
		CacheKey = Key;
		CacheDataItems = new List<SecTrimAccessCacheData>();
		ContainerModifiedUtcTime = DateTime.UtcNow;
		ThrottledUtcTime = DateTime.MinValue;
		ThrottledState = false;
	}

	internal SecTrimAccessCacheDataCollection(string Key, Microsoft.Office.Server.SocialData.SecTrimAccessCacheDataCollection secTrimAccessCacheDataCollection)
	{
		CacheKey = Key;
		CacheDataItems = secTrimAccessCacheDataCollection.CacheDataItems;
		ContainerModifiedUtcTime = secTrimAccessCacheDataCollection.ContainerModifiedUtcTime;
		ThrottledUtcTime = secTrimAccessCacheDataCollection.ThrottledUtcTime;
		ThrottledState = secTrimAccessCacheDataCollection.ThrottledState;
	}

	internal void AddCacheDataItem(SecTrimAccessCacheData secTrimAccessCacheData)
	{
		CacheDataItems.Add(secTrimAccessCacheData);
	}

	public IEnumerator<SecTrimAccessCacheData> GetEnumerator()
	{
		if (CacheDataItems == null)
		{
			throw new InvalidOperationException();
		}
		return CacheDataItems.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		if (CacheDataItems == null)
		{
			throw new InvalidOperationException();
		}
		return CacheDataItems.GetEnumerator();
	}
}
