using System;
using System.Collections;

namespace Microsoft.SharePoint.Library;

[Serializable]
internal struct CsiRefBlob
{
	internal Hashtable clientTable;

	internal bool fEndingSession;

	internal DateTime dtEndingSessionTimeout;

	internal bool fDocumentCoauthored;
}
