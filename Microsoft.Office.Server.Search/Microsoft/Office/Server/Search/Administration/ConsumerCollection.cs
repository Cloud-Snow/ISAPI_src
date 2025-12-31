using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class ConsumerCollection : IEnumerable
{
	private Dictionary<string, Microsoft.Office.Server.Search.Administration.Consumer> consumers;

	private ScopesManager scopesManager;

	private bool populated;

	private object readWriteLock;

	internal Microsoft.Office.Server.Search.Administration.Consumer this[string name] => EnsureRegistered(name);

	public IEnumerator GetEnumerator()
	{
		EnsurePopulated();
		return consumers.Values.GetEnumerator();
	}

	internal ConsumerCollection(ScopesManager scopesManager)
	{
		readWriteLock = new object();
		consumers = new Dictionary<string, Microsoft.Office.Server.Search.Administration.Consumer>(StringComparer.InvariantCultureIgnoreCase);
		this.scopesManager = scopesManager;
		populated = false;
	}

	internal void Refresh()
	{
		Populate();
	}

	internal void Remove(Microsoft.Office.Server.Search.Administration.Consumer consumer)
	{
		lock (readWriteLock)
		{
			consumers.Remove(consumer.Name);
		}
	}

	private Microsoft.Office.Server.Search.Administration.Consumer Add(string name)
	{
		Microsoft.Office.Server.Search.Administration.Consumer consumer = scopesManager.AddConsumer(name, this);
		consumers[name] = consumer;
		return consumer;
	}

	private void EnsurePopulated()
	{
		if (!populated)
		{
			Populate();
		}
	}

	private void Populate()
	{
		ULS.SendTraceTag(1684681841u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ConsumerCollection::Populate");
		lock (readWriteLock)
		{
			Dictionary<string, Microsoft.Office.Server.Search.Administration.Consumer> dictionary = new Dictionary<string, Microsoft.Office.Server.Search.Administration.Consumer>();
			try
			{
				IList<string> list = scopesManager.GetConsumers();
				foreach (string item in list)
				{
					Microsoft.Office.Server.Search.Administration.Consumer value = new Microsoft.Office.Server.Search.Administration.Consumer(item, this, scopesManager);
					dictionary.Add(item, value);
				}
				populated = true;
			}
			catch (Exception innerException)
			{
				throw new Exception(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DatabaseErrorException), innerException);
			}
			consumers = dictionary;
			ULS.SendTraceTag(1684681842u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ConsumerCollection::Populate complete successfully");
		}
	}

	internal Microsoft.Office.Server.Search.Administration.Consumer EnsureRegistered(string name)
	{
		if (!consumers.TryGetValue(name, out var value))
		{
			lock (readWriteLock)
			{
				if (consumers.TryGetValue(name, out value))
				{
					return value;
				}
				return Add(name);
			}
		}
		return value;
	}
}
