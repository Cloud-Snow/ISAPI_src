using System;
using System.Collections.Generic;
using System.Linq;

namespace Microsoft.Office.Server.Search.Query;

internal class ImportMap
{
	private Dictionary<Guid, Microsoft.Office.Server.Search.Query.ImportMapRecord> _mapOriginal;

	private Dictionary<Guid, Microsoft.Office.Server.Search.Query.ImportMapRecord> _mapImported;

	public int Count => _mapImported.Count;

	public List<Microsoft.Office.Server.Search.Query.ImportMapRecord> Records => _mapImported.Values.ToList();

	public ImportMap()
	{
		_mapOriginal = new Dictionary<Guid, Microsoft.Office.Server.Search.Query.ImportMapRecord>();
		_mapImported = new Dictionary<Guid, Microsoft.Office.Server.Search.Query.ImportMapRecord>();
	}

	public void Add(Microsoft.Office.Server.Search.Query.ImportMapRecord record)
	{
		_mapOriginal.Add(record.OriginalId, record);
		_mapImported.Add(record.ImportedId, record);
	}

	public Microsoft.Office.Server.Search.Query.ImportMapRecord GetOriginal(Guid originalId)
	{
		if (!_mapOriginal.TryGetValue(originalId, out var value))
		{
			return null;
		}
		return value;
	}

	public Microsoft.Office.Server.Search.Query.ImportMapRecord GetImported(Guid importedId)
	{
		if (!_mapImported.TryGetValue(importedId, out var value))
		{
			return null;
		}
		return value;
	}
}
