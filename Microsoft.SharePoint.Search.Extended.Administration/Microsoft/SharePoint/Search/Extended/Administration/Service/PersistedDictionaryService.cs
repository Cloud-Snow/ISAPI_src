using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal interface PersistedDictionaryService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool IsDirty(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void SetDirty(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ReadOnlyCollection<KeyValuePair<string, string>> GetEntriesAndSetClean(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void Add(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void ChangeName(string oldName, string newName);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<string> GetAll();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<string> Get(SortField field, SortDirection direction, int offset, int count);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool Contains(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool Remove(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int Count();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void RemoveAll();

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void Clear(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void AddEntry(string name, KeyValuePair<string, string> entry);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IDictionary<string, string> GetAllEntries(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	IDictionary<string, string> GetEntries(string name, SortDirection direction, int offset, int count);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsEntry(string name, KeyValuePair<string, string> entry);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool ContainsEntryKey(string name, string key);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool RemoveEntry(string name, KeyValuePair<string, string> entry);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	bool RemoveEntryKey(string name, string key);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	string GetEntryValue(string name, string key);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	void SetEntryValue(string name, string key, string value);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<string> GetEntryKeys(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	ICollection<string> GetEntryValues(string name);

	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	int CountEntries(string name);
}
