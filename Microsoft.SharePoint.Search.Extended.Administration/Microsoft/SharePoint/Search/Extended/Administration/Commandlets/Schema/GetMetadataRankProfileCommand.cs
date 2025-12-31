using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Get", "FASTSearchMetadataRankProfile")]
internal sealed class GetMetadataRankProfileCommand : SchemaCommandBase
{
	[Alias(new string[] { "RankProfileName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = false, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		RankProfileCollection allRankProfiles = base.Schema.AllRankProfiles;
		if (Name != null)
		{
			WildcardOptions options = WildcardOptions.Compiled | WildcardOptions.IgnoreCase;
			WildcardPattern wildcardPattern = new WildcardPattern(Name, options);
			bool flag = false;
			foreach (RankProfile item in allRankProfiles)
			{
				if (wildcardPattern.IsMatch(item.Name))
				{
					WriteObject(item);
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				WriteError(new ErrorRecord(new ArgumentException("RankProfile " + Name + " does not exist."), ErrorCodeRes.RankProfileDoesNotExistsError, ErrorCategory.ObjectNotFound, null));
			}
			return;
		}
		foreach (RankProfile item2 in allRankProfiles)
		{
			WriteObject(item2);
		}
	}
}
