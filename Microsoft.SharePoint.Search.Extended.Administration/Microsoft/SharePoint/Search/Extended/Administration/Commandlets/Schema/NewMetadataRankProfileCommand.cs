using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("New", "FASTSearchMetadataRankProfile")]
internal sealed class NewMetadataRankProfileCommand : SchemaCommandBase
{
	[Alias(new string[] { "RankProfileTemplate", "T" })]
	[Parameter(ParameterSetName = "Template", Mandatory = false, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public RankProfile Template { get; set; }

	[Alias(new string[] { "RankProfileName", "N" })]
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		string parameterSetName;
		RankProfile sendToPipeline = (((parameterSetName = base.ParameterSetName) == null || !(parameterSetName == "Template")) ? base.Schema.AllRankProfiles.Create(Name) : base.Schema.AllRankProfiles.Create(Name, Template));
		WriteObject(sendToPipeline);
	}
}
