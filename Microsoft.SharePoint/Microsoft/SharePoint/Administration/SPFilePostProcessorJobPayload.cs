using System.Globalization;

namespace Microsoft.SharePoint.Administration;

internal sealed class SPFilePostProcessorJobPayload : SPDocumentChangeProcessingWorkItemPayload
{
	internal string ForceReprocessExtensions { get; set; }

	public override string ToString()
	{
		return base.ToString() + string.Format(CultureInfo.InvariantCulture, "[ForceReprocessExtensions={0}]", new object[1] { ForceReprocessExtensions ?? string.Empty });
	}
}
