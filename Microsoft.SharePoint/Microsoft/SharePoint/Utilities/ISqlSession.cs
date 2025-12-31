using System;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISqlSession : IDisposable
{
	/// <summary>Executes a Transact-SQL query that does not return any rows. This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	/// <returns>A 32-bit integer that indicates the number of rows affected by the command.</returns>
	/// <param name="command">A <see cref="T:System.Data.SqlClient.SqlCommand" /> object that represents the Transact-SQL query to execute. </param>
	int ExecuteNonQuery(SqlCommand command);

	/// <summary>Executes a Transact-SQL query that returns a rowset based on the specified SQL command. This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	/// <returns>A <see cref="T:System.Data.SqlClient.SqlDataReader" /> object that represents the rowset.</returns>
	/// <param name="command">A <see cref="T:System.Data.SqlClient.SqlCommand" /> object that represents the Transact-SQL query to execute. </param>
	SqlDataReader ExecuteReader(SqlCommand command);

	/// <summary>Executes a Transact-SQL query that returns a rowset based on the specified SQL command and behavior. This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	/// <returns>A <see cref="T:System.Data.SqlClient.SqlDataReader" /> object that represents the rowset.</returns>
	/// <param name="command">A <see cref="T:System.Data.SqlClient.SqlCommand" /> object that represents the Transact-SQL query to execute.</param>
	/// <param name="behavior">A bitwise combination of values from the <see cref="T:System.Data.CommandBehavior" />enumeration.</param>
	SqlDataReader ExecuteReader(SqlCommand command, CommandBehavior behavior);

	/// <summary>Executes a series of Transact-SQL queries from a text file based on the specified path. This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	/// <param name="path">A string that contains the fully qualified path to the text file.</param>
	void ExecuteScript(string path);

	/// <summary>Executes a series of Transact-SQL queries from a text file based on the specified path and time allotted for each command to execute. This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	/// <param name="path">A string that contains the fully qualified path to the text file.</param>
	/// <param name="commandTimeout">A 32-bit integer that specifies the time, in seconds, to wait for each command to execute.</param>
	void ExecuteScript(string path, int commandTimeout);

	void ExecuteScript(TextReader textReader, int commandTimeout);

	/// <summary>Commits the Microsoft SQL Server session.</summary>
	void Commit();

	/// <summary>Rolls back the Microsoft SQL Server session. This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	void Rollback();

	/// <summary>Switches the context to the original database being upgraded.</summary>
	void ChangeToOriginalDatabase();
}
