using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Flighting.Runtime;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class VariantConfigurationSnapshotOnPrem : VariantConfigurationSnapshot
{
	internal override string SnippetForJavaScript => _snippetForJavaScript ?? string.Empty;

	internal override string ClientSnippet => _clientSnippet ?? string.Empty;

	internal override int[] ClientVector => _vector;

	internal VariantConfigurationSnapshotOnPrem()
	{
		ULS.SendTraceTag(6836514u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Medium, "Creating onprem snapshot");
		AssignedFlights = new Dictionary<string, SPAssignedFlight>(StringComparer.OrdinalIgnoreCase);
		GenerateClientSnippet();
	}

	public override void AssignAllFlights()
	{
		ULS.SendTraceTag(6836515u, ULSCat.msoulscat_WSS_Flighting, ULSTraceLevel.Verbose, "OnPrem: AssignAllFlights");
	}

	public override T GetExpFeature<T>(ExpFeatureId id, params KeyValuePair<string, string>[] extraContext)
	{
		bool enabled = ExpFeaturesOnPrem.IsExpFeatureEnabled(id);
		object obj = new SPExpFeatureOnPrem(id.FastToString(), enabled);
		return obj as T;
	}
}
