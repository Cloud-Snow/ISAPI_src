using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.EmailDigest.Common;

[DataContract]
internal abstract class ContentBase : IDisposable
{
	[DataMember]
	internal string ServiceName { get; set; }

	[DataMember]
	internal string LinkToDelve { get; set; }

	[DataMember]
	internal string LinkToUnsubscribe { get; set; }

	[DataMember]
	internal string UnsubscribeText { get; set; }

	[DataMember]
	internal Microsoft.Office.Server.Search.EmailDigest.Common.DelveIcon DelveIcon { get; set; }

	[DataMember]
	internal Guid Id { get; set; }

	[DataMember]
	internal abstract Dictionary<string, string> CommonStrings { get; }

	public void Dispose()
	{
	}
}
