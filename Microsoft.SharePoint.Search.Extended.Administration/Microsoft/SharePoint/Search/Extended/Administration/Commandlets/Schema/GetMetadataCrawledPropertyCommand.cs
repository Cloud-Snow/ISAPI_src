using System;
using System.Collections.Generic;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Get", "FASTSearchMetadataCrawledProperty")]
internal sealed class GetMetadataCrawledPropertyCommand : SchemaCommandBase
{
	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public string Filter { get; set; }

	[Parameter(Mandatory = false, Position = 0)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public int? Offset { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public int? Count { get; set; }

	protected override void ProcessRecordInternal()
	{
		string text = Filter ?? "";
		string text2 = Name ?? "";
		int offset = Offset ?? 0;
		int count = Count ?? 2147483646;
		bool flag = false;
		if (text2 != "" && text != "")
		{
			ThrowTerminatingError(new ErrorRecord(new ArgumentException("Specifying both -Name and -Filter is not allowed."), ErrorCodeRes.InvalidParameterSet, ErrorCategory.InvalidArgument, null));
		}
		IEnumerable<CrawledProperty> enumerable = base.Schema.QueryCrawledProperties(text, offset, count);
		if (text2 == "" || text != "")
		{
			foreach (CrawledProperty item in enumerable)
			{
				if (!flag)
				{
					flag = true;
				}
				WriteObject(item);
			}
		}
		else
		{
			WildcardOptions options = WildcardOptions.Compiled | WildcardOptions.IgnoreCase;
			WildcardPattern wildcardPattern = new WildcardPattern(text2, options);
			foreach (CrawledProperty item2 in enumerable)
			{
				if (wildcardPattern.IsMatch(item2.Name))
				{
					WriteObject(item2);
					flag = true;
				}
			}
		}
		if (!flag)
		{
			if (text2 != "")
			{
				WriteError(new ErrorRecord(new ArgumentException("No crawled property with the name " + text2 + " found."), ErrorCodeRes.CrawledPropertyDoesNotExistsError, ErrorCategory.ObjectNotFound, null));
			}
			else if (text != "")
			{
				WriteError(new ErrorRecord(new ArgumentException("No matches for filter " + text + "."), ErrorCodeRes.CrawledPropertyDoesNotExistsError, ErrorCategory.ObjectNotFound, null));
			}
			else
			{
				WriteError(new ErrorRecord(new ArgumentException("No crawled properties found."), ErrorCodeRes.CrawledPropertyDoesNotExistsError, ErrorCategory.ObjectNotFound, null));
			}
		}
	}
}
