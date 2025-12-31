using System;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Runtime;

[Serializable]
public sealed class Subscription
{
	public IDictionary<string, object> ID { get; private set; }

	public string Hash { get; private set; }

	public Subscription(IDictionary<string, object> id, string hash)
	{
		if (id == null || id.Count == 0)
		{
			throw new ArgumentNullException("id");
		}
		if (string.IsNullOrEmpty(hash))
		{
			throw new ArgumentNullException("hash");
		}
		ID = id;
		Hash = hash;
	}
}
