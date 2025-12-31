using System.Globalization;
using System.Xml.Linq;

namespace Microsoft.SharePoint.Administration;

internal class SPDocumentChangeProcessingWorkItemPayload
{
	internal bool IsFolder { get; set; }

	internal byte FileLevel { get; set; }

	internal XElement EnumerationStateNode { get; set; }

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "[IsFolder={0}][FileLevel={1}][StateNodeIsEmpty={2}]", new object[3]
		{
			IsFolder,
			FileLevel,
			EnumerationStateNode == null
		});
	}
}
