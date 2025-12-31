using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines methods and properties that handle an LobSystemInstance object.</summary>
public interface ILobSystemInstance : IMetadataObject, IMetadataStruct
{
	/// <summary>Retrieves the current connection to this LobSystem instance.</summary>
	/// <returns>The current connection object.</returns>
	object CurrentConnection { get; }

	/// <summary>Returns the LobSystem object of this instance.</summary>
	/// <returns>The LobSystem of the instance.</returns>
	ILobSystem GetLobSystem();

	/// <summary>Returns the data classes of the LobSystem object of this instance.</summary>
	/// <returns>The collection of data classes.</returns>
	INamespacedDataClassDictionaryDictionary GetDataClasses();

	/// <summary>Returns the entities of the LobSystem object of this instance.</summary>
	/// <returns>The collection of entities.</returns>
	INamespacedEntityDictionaryDictionary GetEntities();

	/// <summary>Opens a connection to this LobSystem instance.</summary>
	void OpenConnection();

	/// <summary>Closes the connection to this instance of the ILobSystem object.</summary>
	void CloseConnection();

	/// <summary>Flushes the connections to this LobSystem instance.</summary>
	void FlushConnections();

	/// <summary>Associates the given connection to the current thread of control, which is then used for all operations executed on this thread. </summary>
	/// <param name="connection">The given connection to associate.</param>
	void AssociateConnection(object connection);

	/// <summary>Disassociates the current thread from any connection object. </summary>
	void DisassociateConnection();
}
