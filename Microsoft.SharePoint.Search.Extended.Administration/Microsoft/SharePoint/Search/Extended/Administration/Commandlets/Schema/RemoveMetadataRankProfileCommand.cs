using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Remove", "FASTSearchMetadataRankProfile", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal sealed class RemoveMetadataRankProfileCommand : SchemaCommandBase
{
	private bool force;

	[Parameter(ParameterSetName = "RankProfile", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public RankProfile RankProfile { get; set; }

	[Alias(new string[] { "RankProfileName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	[Parameter]
	public SwitchParameter Force
	{
		get
		{
			return force;
		}
		set
		{
			force = value;
		}
	}

	protected override void ProcessRecordInternal()
	{
		RankProfile rankProfile = null;
		switch (base.ParameterSetName)
		{
		case "RankProfile":
			rankProfile = RankProfile;
			break;
		case "Name":
			rankProfile = base.Schema.AllRankProfiles[Name];
			break;
		}
		if (rankProfile == null)
		{
			throw new AdminException(ErrorCodeRes.RankProfileDoesNotExistsError, Name);
		}
		if ((bool)Force || ShouldProcess($"{rankProfile.Name}"))
		{
			WriteVerbose($"Removing Rank Profile {rankProfile.Name}");
			rankProfile.Delete();
		}
	}
}
