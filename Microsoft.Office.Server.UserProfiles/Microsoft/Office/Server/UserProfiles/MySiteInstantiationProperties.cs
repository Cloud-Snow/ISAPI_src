using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles;

[Serializable]
internal class MySiteInstantiationProperties : ISerializable
{
	private int retryCount;

	private int lcid;

	public int RetryCount
	{
		get
		{
			return retryCount;
		}
		set
		{
			retryCount = value;
		}
	}

	public int PreferredLanguage
	{
		get
		{
			return lcid;
		}
		set
		{
			lcid = value;
		}
	}

	public MySiteInstantiationProperties()
	{
	}

	public void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		if (info != null)
		{
			info.AddValue("retryCount", retryCount, typeof(int));
			info.AddValue("lcid", lcid, typeof(int));
		}
	}

	public MySiteInstantiationProperties(SerializationInfo info, StreamingContext context)
	{
		if (info != null)
		{
			retryCount = (int)info.GetValue("retryCount", typeof(int));
			lcid = (int)info.GetValue("lcid", typeof(int));
		}
	}
}
