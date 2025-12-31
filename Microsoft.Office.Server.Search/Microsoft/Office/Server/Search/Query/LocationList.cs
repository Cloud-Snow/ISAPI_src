using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class LocationList : List<Location>, IDisposable
{
	internal enum ExecutionStrategies
	{
		WAITFORALL,
		WAITFORTHISLIST,
		WAITFORONELOCATION
	}

	protected int _itemsPerPage = 10;

	protected int _startItem = 1;

	internal ExecutionStrategies _xstrategy = ExecutionStrategies.WAITFORTHISLIST;

	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int ItemsPerPage
	{
		get
		{
			return _itemsPerPage;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Federation_Boundary, CultureInfo.InvariantCulture), new object[2] { "ItemsPerPage", "1" }));
			}
			_itemsPerPage = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int StartItem
	{
		get
		{
			return _startItem;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.Federation_Boundary, CultureInfo.InvariantCulture), new object[2] { "StartItem", "1" }));
			}
			_startItem = value;
		}
	}

	internal virtual ExecutionStrategies ExecutionStrategy => _xstrategy;

	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int ReturnedResults
	{
		get
		{
			int num = 0;
			using Enumerator enumerator = GetEnumerator();
			while (enumerator.MoveNext())
			{
				Location current = enumerator.Current;
				if (current != null)
				{
					num += current.ReturnedResults;
				}
			}
			return num;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int TotalResults
	{
		get
		{
			int num = 0;
			using Enumerator enumerator = GetEnumerator();
			while (enumerator.MoveNext())
			{
				Location current = enumerator.Current;
				if (current != null)
				{
					num += current.TotalResults;
				}
			}
			return num;
		}
	}

	public int TotalResultsIncludingDuplicates
	{
		get
		{
			int num = 0;
			using Enumerator enumerator = GetEnumerator();
			while (enumerator.MoveNext())
			{
				Location current = enumerator.Current;
				if (current != null)
				{
					num += current.TotalResultsIncludingDuplicates;
				}
			}
			return num;
		}
	}

	public LocationList()
	{
		_itemsPerPage = 10;
		ULS.SendTraceTag(1684827961u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "New LocationList");
	}

	internal virtual void Add(string locationID, SearchServiceApplicationProxy searchAppProxy)
	{
		Location item = new Location(locationID, searchAppProxy);
		Add(item);
	}

	internal virtual XmlDocument AggregateResults(QueryManager qdra)
	{
		return AggregateResults(qdra, ItemsPerPage, StartItem);
	}

	internal virtual XmlDocument AggregateResults(QueryManager qdra, int count)
	{
		return AggregateResults(qdra, count, StartItem);
	}

	/// <returns>Returns 
	/// <see cref="T:System.Xml.XmlDocument" />
	/// .</returns>
	/// <param name="qdra"></param>
	/// <param name="count"></param>
	/// <param name="start"></param>
	public virtual XmlDocument AggregateResults(QueryManager qdra, int count, int start)
	{
		if (qdra == null)
		{
			throw new ArgumentNullException("qdra");
		}
		if (count < 1 || start < 1)
		{
			throw new ArgumentOutOfRangeException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Federation_CountStartMoreThanZero));
		}
		XmlNode xmlNode = null;
		XmlDocument xmlDocument = null;
		using (Enumerator enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				Location current = enumerator.Current;
				if (current == null || current.MappedQueryTemplateUrl == null)
				{
					continue;
				}
				if (current._result == null)
				{
					current.Wait();
				}
				if (current._result == null || current.ex != null)
				{
					continue;
				}
				if (qdra.TrimDuplicates)
				{
					if (current._resultUsed)
					{
						continue;
					}
					current._resultUsed = true;
				}
				if (xmlNode == null)
				{
					xmlDocument = current._result;
					if (xmlDocument == null)
					{
						continue;
					}
					foreach (XmlNode item in xmlDocument)
					{
						if (item.NodeType == XmlNodeType.Element)
						{
							xmlNode = item;
							break;
						}
					}
					continue;
				}
				XmlDocument result = current._result;
				if (result == null)
				{
					continue;
				}
				foreach (XmlNode item2 in result)
				{
					if (item2.NodeType != XmlNodeType.Element)
					{
						continue;
					}
					foreach (XmlElement item3 in item2)
					{
						XmlNode newChild = xmlDocument.ImportNode(item3, deep: true);
						xmlNode.AppendChild(newChild);
					}
				}
			}
		}
		if (xmlNode == null)
		{
			Exception ex = null;
			using (Enumerator enumerator5 = GetEnumerator())
			{
				while (enumerator5.MoveNext())
				{
					Location current2 = enumerator5.Current;
					if (current2 != null)
					{
						if (!(current2.ex is TimeoutException))
						{
							return null;
						}
						ex = current2.ex;
					}
				}
			}
			if (ex != null)
			{
				throw new TimeoutException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Federation_AllTimedOut), ex);
			}
		}
		return xmlDocument;
	}

	public void Close()
	{
		Dispose();
	}

	public void Dispose()
	{
		using Enumerator enumerator = GetEnumerator();
		while (enumerator.MoveNext())
		{
			enumerator.Current?.Close();
		}
	}

	internal void RequestCompleted(XmlDocument xmlDoc)
	{
	}
}
