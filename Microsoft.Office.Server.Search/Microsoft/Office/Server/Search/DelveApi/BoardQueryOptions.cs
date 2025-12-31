using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.DelveApi.Utils;

namespace Microsoft.Office.Server.Search.DelveApi;

internal sealed class BoardQueryOptions
{
	public string BoardName { get; set; }

	public List<ulong> ActivityTagIds { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.MiddleTierQueryOptions QueryOptions { get; set; }

	public void SetActivityTags(string activityTagIds)
	{
		List<ulong> list = new List<ulong>();
		try
		{
			string[] array = Microsoft.Office.Server.Search.DelveApi.Utils.MiddleTierUtils.ConvertQueryStringParameterToArray(activityTagIds);
			if (array != null)
			{
				list = array.Select(ulong.Parse).ToList();
			}
		}
		catch (FormatException)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "Cannot parse activityTagIds parameter.");
		}
		if (list.Count == 0)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "Request contains invalid activityTagIds.");
		}
		ActivityTagIds = list;
	}
}
