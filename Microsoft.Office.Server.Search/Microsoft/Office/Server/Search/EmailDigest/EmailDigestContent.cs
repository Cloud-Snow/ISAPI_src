using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.EmailDigest.Common;

namespace Microsoft.Office.Server.Search.EmailDigest;

[DataContract]
internal class EmailDigestContent : Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase
{
	[DataMember]
	internal List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument> Documents { get; set; }

	[DataMember]
	internal override Dictionary<string, string> CommonStrings => Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.CommonStrings();

	public new void Dispose()
	{
		base.Dispose();
		if (Documents == null)
		{
			return;
		}
		foreach (Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document in Documents)
		{
			document.Dispose();
		}
	}
}
