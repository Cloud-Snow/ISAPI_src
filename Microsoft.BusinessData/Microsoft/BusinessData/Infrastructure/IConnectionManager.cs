using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents an interface for managing connections to an external data system.</summary>
public interface IConnectionManager
{
	/// <summary>Initializes the Connection Manager with the given LobSystem instance.</summary>
	/// <param name="lobSystemInstance">The LobSystem instance.</param>
	void Initialize(ILobSystemInstance lobSystemInstance);

	/// <summary>Gets a connection to the LobSystemInstance this connection manager was initialized with.</summary>
	/// <returns>The connection object.</returns>
	object GetConnection();

	/// <summary>Closes the connection.</summary>
	/// <param name="connection">The connection object.</param>
	void CloseConnection(object connection);

	/// <summary>Attempts to flush all connections in any connection pool maintained for the related LobSystemInstance object.</summary>
	void FlushConnections();
}
