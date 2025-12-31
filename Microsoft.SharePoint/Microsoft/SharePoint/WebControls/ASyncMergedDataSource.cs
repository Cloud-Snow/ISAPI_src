using System;
using System.Threading;
using System.Xml;
using System.Xml.XPath;
using Microsoft.SharePoint.Dsp;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

internal class ASyncMergedDataSource : MergedDataSource
{
	private XmlDocument[] _xmlDocuments;

	protected XmlDocument[] XmlDocuments
	{
		get
		{
			if (_xmlDocuments == null)
			{
				_xmlDocuments = new XmlDocument[base.DataSourceCount];
			}
			return _xmlDocuments;
		}
	}

	public ASyncMergedDataSource(MergeType mergeType)
	{
		_mergeType = mergeType;
	}

	private static void GetNavigatorData(object state)
	{
		DataSourceState dataSourceState = (DataSourceState)state;
		try
		{
			dataSourceState._aggregateNavigators[dataSourceState._index] = dataSourceState._dataSource.GetXPathNavigator();
		}
		finally
		{
			dataSourceState._manualEvent.Set();
		}
	}

	protected override XmlDocument GetNthXmlDocument(int nIndex, ResultContentType eQueryType)
	{
		return XmlDocuments[nIndex];
	}

	private static void GetXmlData(object state)
	{
		DataSourceState dataSourceState = (DataSourceState)state;
		try
		{
			dataSourceState._xmlDocuments[dataSourceState._index] = dataSourceState._dataSource.GetXMLDom(dataSourceState._eQueryType);
		}
		finally
		{
			dataSourceState._manualEvent.Set();
		}
	}

	public override XPathNavigator GetXPathNavigator()
	{
		if (base.DataSourceCount <= 1)
		{
			IDataSourceConsumer.ThrowGenericException();
		}
		ManualResetEvent[] array = new ManualResetEvent[_dataSources.Count];
		XPathNavigator[] array2 = new XPathNavigator[base.DataSourceCount];
		for (int i = 0; i < _dataSources.Count; i++)
		{
			array[i] = new ManualResetEvent(initialState: false);
			DataSourceState state = new DataSourceState(GetDataSource(i), array[i], i, array2);
			SPThreadPool.QueueUserWorkItemWithImpersonation(GetNavigatorData, state);
		}
		WaitHandle.WaitAll(array);
		for (int j = 0; j < _dataSources.Count; j++)
		{
			base.AggregateNavigator.AddNavigator(array2[j]);
		}
		return base.AggregateNavigator;
	}

	public override XmlDocument GetXMLDom(ResultContentType eQueryType)
	{
		if (base.DataSourceCount <= 1)
		{
			throw new Exception();
		}
		if (eQueryType != ResultContentType.DataOnly)
		{
			ManualResetEvent[] array = new ManualResetEvent[_dataSources.Count];
			for (int i = 0; i < _dataSources.Count; i++)
			{
				array[i] = new ManualResetEvent(initialState: false);
				DataSourceState state = new DataSourceState(GetDataSource(i), array[i], i, eQueryType, XmlDocuments);
				SPThreadPool.QueueUserWorkItemWithImpersonation(GetXmlData, state);
			}
			WaitHandle.WaitAll(array);
		}
		return MergeXmlDocument(eQueryType);
	}
}
