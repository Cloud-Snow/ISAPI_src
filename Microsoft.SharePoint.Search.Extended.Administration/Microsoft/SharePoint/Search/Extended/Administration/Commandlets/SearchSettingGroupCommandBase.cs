using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

internal abstract class SearchSettingGroupCommandBase : CommandBase, IDisposable
{
	public const string SEARCH_SETTING_GROUP_SUFFIX = "FASTSearchSearchSettingGroup";

	private static KeywordContext privateContext;

	protected KeywordContext keywordContext
	{
		get
		{
			if (privateContext == null)
			{
				privateContext = new KeywordContext();
			}
			return privateContext;
		}
		set
		{
			privateContext = value;
		}
	}

	protected override void BeginProcessingInternal()
	{
	}

	protected override void EndProcessingInternal()
	{
	}

	protected override void StopProcessingInternal()
	{
	}

	public new void Dispose()
	{
		base.Dispose();
		GC.SuppressFinalize(this);
	}

	private void PerformCleanup()
	{
		if (keywordContext != null)
		{
			keywordContext.Dispose();
		}
		keywordContext = null;
	}

	~SearchSettingGroupCommandBase()
	{
		PerformCleanup();
	}
}
