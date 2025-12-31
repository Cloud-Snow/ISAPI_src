using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Search.Platform.Parallax.DataLoad;

namespace Microsoft.SharePoint.Flighting.Runtime;

internal class StringDataLoader : DataLoader
{
	private string datasourceName;

	private string datasourceContent;

	private IEnumerable<string> DataSourceNames
	{
		get
		{
			yield return datasourceName;
		}
	}

	internal StringDataLoader(string datasourceName, string datasourceContent)
	{
		this.datasourceName = datasourceName;
		this.datasourceContent = datasourceContent;
	}

	protected override void OnInitialized()
	{
		ExecuteTransaction(delegate(TransactionContext context)
		{
			Func<TextReader> contentAccessor = () => new StringReader(datasourceContent);
			context.LoadDataSource(datasourceName, contentAccessor);
			return TransactionResult.Commit;
		}, DataSourceNames);
	}
}
