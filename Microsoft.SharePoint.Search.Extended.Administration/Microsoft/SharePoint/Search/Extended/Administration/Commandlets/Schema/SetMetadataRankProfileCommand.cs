using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Set", "FASTSearchMetadataRankProfile")]
internal sealed class SetMetadataRankProfileCommand : SchemaCommandBase
{
	[Parameter(ParameterSetName = "RankProfile", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public RankProfile RankProfile { get; set; }

	[Alias(new string[] { "RankProfileName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

	[Parameter(Mandatory = false)]
	public string RankModelName { get; set; }

	[Parameter(Mandatory = false)]
	public long? StopWordThreshold { get; set; }

	[Parameter(Mandatory = false)]
	public long? PositionStopWordThreshold { get; set; }

	[Parameter(Mandatory = false)]
	public int? QualityWeight { get; set; }

	[Parameter(Mandatory = false)]
	public int? AuthorityWeight { get; set; }

	[Parameter(Mandatory = false)]
	public int? QueryAuthorityWeight { get; set; }

	[Parameter(Mandatory = false)]
	public int? FreshnessWeight { get; set; }

	[Parameter(Mandatory = false)]
	public ManagedProperty FreshnessManagedPropertyReference { get; set; }

	[Parameter(Mandatory = false, HelpMessage = "0=Second, 1=Minute, 2=Hour, 3=Day, 4=Year")]
	public int? FreshnessResolution { get; set; }

	protected override void ProcessRecordInternal()
	{
		RankProfile rankProfile = base.ParameterSetName switch
		{
			"RankProfile" => RankProfile, 
			"Name" => base.Schema.AllRankProfiles[Name], 
			_ => throw new AdminException(ErrorCodeRes.InvalidParameterSet), 
		};
		if (RankModelName != null)
		{
			rankProfile.RankModelName = RankModelName;
		}
		if (StopWordThreshold.HasValue)
		{
			rankProfile.StopWordThreshold = StopWordThreshold.Value;
		}
		if (PositionStopWordThreshold.HasValue)
		{
			rankProfile.PositionStopWordThreshold = PositionStopWordThreshold.Value;
		}
		if (QualityWeight.HasValue)
		{
			rankProfile.QualityWeight = QualityWeight.Value;
		}
		if (AuthorityWeight.HasValue)
		{
			rankProfile.AuthorityWeight = AuthorityWeight.Value;
		}
		if (QueryAuthorityWeight.HasValue)
		{
			rankProfile.QueryAuthorityWeight = QueryAuthorityWeight.Value;
		}
		if (FreshnessWeight.HasValue)
		{
			rankProfile.FreshnessWeight = FreshnessWeight.Value;
		}
		if (FreshnessManagedPropertyReference != null)
		{
			rankProfile.FreshnessManagedPropertyReference = FreshnessManagedPropertyReference;
		}
		if (FreshnessResolution.HasValue)
		{
			DateTimeResolutionType dateTimeResolutionType = SchemaMethods.GetDateTimeResolutionType(FreshnessResolution.Value);
			rankProfile.FreshnessResolution = dateTimeResolutionType;
		}
		rankProfile.Update();
		WriteObject(rankProfile);
	}
}
