using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;

namespace Microsoft.SharePoint.Utilities.Sql;

internal class StoredProcedureInfoGenerator
{
	private const string RegexPattern = "\\s*((ALTER)|(^CREATE))\\s+PROC(EDURE)?\\s+(?<name>[\\[\\]\\._\\w]+)";

	private const string RegexReferencePattern = "proc_[\\w_]+";

	private const string ParamRegexPattern = "\\s*(?<name>@[\\w@]+)\\s+(?<type>\\w+(\\([\\w\\d]+\\))?)(?<default>\\s*=\\s*[\\'\\-A-Za-z0-9]+)?(?<output>\\s+OUT(PUT)?)?";

	private static Regex s_RegexProc = new Regex("\\s*((ALTER)|(^CREATE))\\s+PROC(EDURE)?\\s+(?<name>[\\[\\]\\._\\w]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline);

	private static Regex s_RegexReference = new Regex("proc_[\\w_]+", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline);

	private static Regex s_RegexParam = new Regex("\\s*(?<name>@[\\w@]+)\\s+(?<type>\\w+(\\([\\w\\d]+\\))?)(?<default>\\s*=\\s*[\\'\\-A-Za-z0-9]+)?(?<output>\\s+OUT(PUT)?)?", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	public static void CheckStoredProcUsage(string sqlFile, string sprocsListFile)
	{
		string[] array = File.ReadAllLines(sprocsListFile);
		using TextReader textReader = File.OpenText(sqlFile);
		string text = null;
		while ((text = textReader.ReadLine()) != null)
		{
			MatchCollection matchCollection = s_RegexReference.Matches(text);
			for (int i = 0; i < matchCollection.Count; i++)
			{
				string text2 = matchCollection[i].Value.Trim();
				bool flag = false;
				for (int j = 0; j < array.Length; j++)
				{
					string strB = array[j].Trim();
					if (string.Compare(text2, strB, StringComparison.OrdinalIgnoreCase) == 0)
					{
						flag = true;
						break;
					}
				}
				if (!flag)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "StoredProcedureInfoGenerator : ERROR {0} referenced in file {1} is not defined in {2}.", new object[3] { text2, sqlFile, sprocsListFile }));
				}
			}
		}
	}

	public static void GetStoredProcInfo(SqlSchema schema, string inputFile, string sqlInternalFile, SortedList<string, List<StoredProcedureParameterInfo>> procs)
	{
		using TextReader textReader = File.OpenText(inputFile);
		bool flag = false;
		bool flag2 = false;
		bool flag3 = false;
		string text = null;
		List<StoredProcedureParameterInfo> list = null;
		int num = 0;
		string text2 = "[" + schema.SchemaName + "].";
		string text3 = schema.SchemaName + ".";
		WhiteListFile whiteListFile = null;
		if (!string.IsNullOrEmpty(sqlInternalFile) && File.Exists(sqlInternalFile))
		{
			whiteListFile = WhiteListFile.Load(sqlInternalFile);
		}
		string text4;
		while ((text4 = textReader.ReadLine()) != null)
		{
			num++;
			Match match = s_RegexProc.Match(text4);
			if (match.Success)
			{
				if (flag || flag2)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Unexpected CREATE PROCEDURE inside another CREATE PROCEDURE. File {0}, line {1}", new object[2] { inputFile, num }));
				}
				flag = (flag2 = true);
				Group obj = match.Groups["name"];
				text = obj.Value;
				if (text.StartsWith(text2, StringComparison.OrdinalIgnoreCase))
				{
					text = text.Replace(text2, "");
				}
				else
				{
					if (!text.StartsWith(text3, StringComparison.OrdinalIgnoreCase))
					{
						throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Stored procedure {0} does not specify default schema {1}", new object[2] { text, text2 }));
					}
					text = text.Replace(text3, "");
				}
				text = text.Replace("[", "");
				text = text.Replace("]", "");
				list = new List<StoredProcedureParameterInfo>();
				if (obj.Index + obj.Length < text4.Length)
				{
					ParseParameters(schema, text4.Substring(obj.Index + obj.Length), list);
				}
			}
			else if (string.Compare(text4.Trim(), "GO", StringComparison.OrdinalIgnoreCase) == 0)
			{
				if (flag && !flag3)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "SET NOCOUNT does not exist in stored procedure {2}.  File {0}, line {1}", new object[3] { text, inputFile, num }));
				}
				flag = false;
				flag3 = false;
			}
			else if (string.Compare(text4.Trim(), "AS", StringComparison.OrdinalIgnoreCase) == 0)
			{
				if (flag && flag2)
				{
					if (procs.ContainsKey(text))
					{
						if (list.Count != procs[text].Count)
						{
							throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Duplicate procedures with name {0} have different numbers of parameters.", new object[1] { text }));
						}
						for (int i = 0; i < list.Count; i++)
						{
							if (list[i].DbType != procs[text][i].DbType || list[i].Size != procs[text][i].Size)
							{
								throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Duplicate procedures with name {0} have different types of parameters.", new object[1] { text }));
							}
						}
					}
					else if (whiteListFile == null || !whiteListFile.ContainsObject(text))
					{
						procs.Add(text, list);
					}
				}
				flag2 = false;
			}
			else if (text4.Trim().StartsWith("SET NOCOUNT", StringComparison.OrdinalIgnoreCase))
			{
				if (flag)
				{
					flag3 = true;
				}
			}
			else if (flag && flag2)
			{
				try
				{
					ParseParameters(schema, text4, list);
				}
				catch (Exception ex)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "StoredProcedureInfoGenerator : ERROR Cannot parse stored procedure {0}. {1}.", new object[2] { text, ex }));
				}
			}
		}
	}

	public static void GenerateStoredProcInfo(SqlSchema schema, SortedList<string, List<StoredProcedureParameterInfo>> procs, string database, string outputFile)
	{
		using TextWriter textWriter = new StreamWriter(File.Open(outputFile, FileMode.Create));
		textWriter.WriteLine("\r\nusing System;\r\nusing System.Collections.Generic;\r\nusing System.Text;\r\nusing System.Data;\r\nusing System.Data.SqlClient;\r\n#if WSS\r\nusing Microsoft.SharePoint.Utilities;\r\nusing Microsoft.SharePoint.Utilities.Sql;\r\nnamespace Microsoft.SharePoint\r\n#else\r\nusing Microsoft.Office.Server.Data.Sql;\r\nnamespace Microsoft.Office.Server.Data.Sql\r\n#endif\r\n{{\r\n    internal static class SPStoredProcedures{0}\r\n    {{\r\n        private static Dictionary<string, List<StoredProcedureParameterInfo> > s_procs;\r\n        private static object s_Lock = new object();\r\n\r\n        internal static void Ensure() {{}}\r\n        \r\n        static SPStoredProcedures{0}()\r\n        {{\r\n            Init(\"{0}\");\r\n        }}", database);
		string format = "\r\n        internal class {0}\r\n        {{\r\n            private DataTable m_data;\r\n\r\n            internal {0}(SPSqlCommand cmd, string fieldName)\r\n            {{\r\n                m_data = Schema.GetSchema(\"{1}\").TVPs[\"{0}\"].BindToSqlCommand(cmd, fieldName);\r\n            }}";
		Dictionary<string, TableValuedParameter> tVPs = schema.TVPs;
		foreach (TableValuedParameter value2 in tVPs.Values)
		{
			textWriter.WriteLine(format, value2.Name, database);
			textWriter.Write("\r\n            internal void Add(");
			bool flag = true;
			foreach (Column value3 in value2.Columns.Values)
			{
				bool flag2 = false;
				if (value3.BaseType == SqlDbType.Binary || value3.BaseType == SqlDbType.VarBinary || value3.BaseType == SqlDbType.VarChar || value3.BaseType == SqlDbType.NVarChar)
				{
					flag2 = true;
				}
				bool bNullable;
				string arg = SqlDbTypeToCSVarType(value3.BaseType, out bNullable);
				textWriter.Write((flag ? "" : ", ") + "{0}{2}{1}", arg, value3.Name, (value3.Nullable && !flag2) ? "? " : " ");
				flag = false;
			}
			textWriter.Write(")\r\n            {");
			foreach (Column value4 in value2.Columns.Values)
			{
				if ((value4.BaseType == SqlDbType.Binary || value4.BaseType == SqlDbType.VarBinary || value4.BaseType == SqlDbType.VarChar || value4.BaseType == SqlDbType.NVarChar) && value4.Size != -1)
				{
					SqlDbTypeToCSVarType(value4.BaseType, out var _);
					textWriter.Write("\r\n                if ({0} != null && {0}.Length > {1})\r\n                    throw new ArgumentException(\"Length of parameter {0} exceeds specified max for the column\");", value4.Name, value4.Size);
				}
			}
			textWriter.Write("\r\n                m_data.Rows.Add(");
			flag = true;
			foreach (Column value5 in value2.Columns.Values)
			{
				textWriter.Write((flag ? "" : ", ") + value5.Name);
				flag = false;
			}
			textWriter.WriteLine(");\r\n            }\r\n        }");
		}
		string format2 = "\r\n        private static void GetStoredProceduresBatch{0}(Dictionary<string, List<StoredProcedureParameterInfo>> procs)\r\n        {{\r\n            List<StoredProcedureParameterInfo> parameters;\r\n";
		string value = "        }";
		string format3 = "\r\n            //////////////////////\r\n            parameters = new List<StoredProcedureParameterInfo>();\r\n            procs.Add(\"{0}\", parameters);                \r\n";
		string format4 = "            parameters.Add(new StoredProcedureParameterInfo(\"{0}\", SqlDbType.{1}, {2}, {3}, {4}));";
		string format5 = "            parameters.Add(new StoredProcedureParameterInfo(\"{0}\", Schema.GetSchema(\"{2}\").TVPs[\"{1}\"]));";
		int num = 0;
		int num2 = 0;
		foreach (string key in procs.Keys)
		{
			if (num2 == 0)
			{
				textWriter.Write(format2, num);
			}
			textWriter.WriteLine(format3, key);
			textWriter.WriteLine(format4, "@RETURN_VALUE", "Int", "0", "true", "false");
			foreach (StoredProcedureParameterInfo item in procs[key])
			{
				if (item.DbType != SqlDbType.Structured)
				{
					textWriter.WriteLine(format4, item.Name, Enum.GetName(typeof(SqlDbType), item.DbType), item.Size, item.Output ? "true" : "false", item.HasDefault ? "true" : "false");
				}
				else
				{
					textWriter.WriteLine(format5, item.Name, item.TypeName, database);
				}
			}
			num2++;
			if (num2 == 10)
			{
				textWriter.WriteLine(value);
				num++;
				num2 = 0;
			}
		}
		if (num2 != 0)
		{
			textWriter.WriteLine(value);
		}
		else
		{
			num--;
		}
		textWriter.WriteLine("\r\n        private static void Init(string database)\r\n        {\r\n            if (s_procs == null)\r\n            {\r\n                lock (s_Lock)\r\n                {\r\n                    if (s_procs == null)\r\n                    {\r\n                        Dictionary<string, List<StoredProcedureParameterInfo> > procs = new Dictionary<string, List<StoredProcedureParameterInfo> >();");
		string format6 = "                        SPStoredProcedures{0}.GetStoredProceduresBatch{1}(procs);";
		for (int i = 0; i <= num; i++)
		{
			textWriter.WriteLine(format6, database, i);
		}
		textWriter.WriteLine("\r\n                        s_procs = procs;\r\n                        SPStoredProcedures.Add(database, procs);\r\n                    }\r\n                }\r\n            }\r\n        }\r\n");
		foreach (string key2 in procs.Keys)
		{
			string text = null;
			foreach (StoredProcedureParameterInfo item2 in procs[key2])
			{
				if (!(item2.Name == "@RequestGuid"))
				{
					string text2 = item2.Name.Replace("@", "");
					bool bNullable3;
					string text3 = SqlDbTypeToCSVarType(item2.DbType, out bNullable3);
					bool flag3 = item2.DbType == SqlDbType.Structured;
					if (flag3)
					{
						text3 = item2.TypeName;
					}
					text = ((text != null) ? (text + ", " + (item2.Output ? "out SqlParameter" : ((flag3 ? "out " : "") + text3 + (bNullable3 ? "?" : ""))) + " " + text2) : ((item2.Output ? "out SqlParameter" : ((flag3 ? "out " : "") + text3 + (bNullable3 ? "?" : ""))) + " " + text2));
				}
			}
			string format7 = "\r\n        internal static SPSqlCommand {0}(\r\n            {1})\r\n        {{";
			string format8 = "\r\n            SPSqlCommand command = new SPSqlCommand();\r\n\r\n            try\r\n            {{\r\n                command.SetStoredProcedure(\"{1}.{0}\");";
			textWriter.Write(format7, key2, text);
			foreach (StoredProcedureParameterInfo item3 in procs[key2])
			{
				if (!(item3.Name == "@RequestGuid") && (item3.DbType == SqlDbType.Binary || item3.DbType == SqlDbType.VarBinary || item3.DbType == SqlDbType.VarChar || item3.DbType == SqlDbType.NVarChar) && item3.Size != -1 && !item3.Output)
				{
					textWriter.Write("\r\n            if ({0} != null && {0}.Length > {1})\r\n                throw new ArgumentException(\"Length of parameter {0} exceeds specified max for the column\");", item3.Name.Replace("@", ""), item3.Size);
				}
			}
			textWriter.Write(format8, key2, schema.SchemaName);
			foreach (StoredProcedureParameterInfo item4 in procs[key2])
			{
				if (item4.Name == "@RequestGuid")
				{
					continue;
				}
				string text4 = "\r\n                if ({3} == null)\r\n                    command.Parameters.Add(\"{0}\", SqlDbType.{1}).Value = DBNull.Value;\r\n                else\r\n                    command.Parameters.Add(\"{0}\", SqlDbType.{1}).Value = ({2}){3};";
				string text5 = "\r\n                if ({3} != null)\r\n                    command.Parameters.Add(\"{0}\", SqlDbType.{1}).Value = ({2}){3};";
				string format9 = "\r\n                {0} = command.Parameters.Add(\"{1}\", SqlDbType.{2});\r\n                {0}.Direction = ParameterDirection.Output;";
				string format10 = "\r\n                {0} = command.Parameters.Add(\"{1}\", SqlDbType.{2}, {3});\r\n                {0}.Direction = ParameterDirection.Output;";
				string format11 = "\r\n                {0} = new {1}(command, \"{2}\");";
				if (item4.DbType == SqlDbType.Structured)
				{
					textWriter.WriteLine(format11, item4.Name.Replace("@", ""), item4.TypeName, item4.Name);
				}
				else if (item4.Output)
				{
					if (item4.DbType == SqlDbType.NVarChar || item4.DbType == SqlDbType.VarChar || item4.DbType == SqlDbType.VarBinary)
					{
						textWriter.WriteLine(format10, item4.Name.Replace("@", ""), item4.Name, item4.DbType.ToString(), item4.Size.ToString(CultureInfo.InvariantCulture));
					}
					else
					{
						textWriter.WriteLine(format9, item4.Name.Replace("@", ""), item4.Name, item4.DbType.ToString());
					}
				}
				else
				{
					textWriter.WriteLine(item4.HasDefault ? text5 : text4, item4.Name, item4.DbType.ToString(), SqlDbTypeToCSVarType(item4.DbType, out var _), item4.Name.Replace("@", ""));
				}
			}
			textWriter.WriteLine("\r\n            }\r\n            catch\r\n            {\r\n                command.Dispose();\r\n                throw;\r\n            }\r\n            return command;\r\n        }\r\n");
		}
		textWriter.WriteLine("\r\n    }\r\n}    \r\n");
	}

	public static void GenerateStoredProcCppLayer(SortedList<string, List<StoredProcedureParameterInfo>> procs, string outputHppFile, string outputCppFile)
	{
		using (TextWriter textWriter = new StreamWriter(File.Open(outputHppFile, FileMode.Create)))
		{
			textWriter.WriteLine("\r\n//--- generated by StoredProcedureInfoGenerator.exe\r\n\r\n#define DB_PARAM_NULL ((void *)0)\r\n\r\n#pragma warning(push)\r\n#pragma warning(disable:4251) // 'identifier' : class 'type' needs to have dll-interface to be used by clients of class 'type2'\r\n#pragma warning(disable:4275) // non - DLL-interface classkey 'identifier' used as base for DLL-interface classkey 'identifier'\r\n\r\nstruct VwelExport VstoredProcedureBinaryParam\r\n{\r\n    const Vbyte *pData;\r\n    Vuint32 cbData;\r\n};\r\n\r\nclass StoredProcedureOutputParam\r\n{\r\npublic:\r\n\tStoredProcedureOutputParam(Vint32 *piOrd, Vint32 cbMax)\r\n\t{\r\n\t\tm_piOrd = piOrd;\r\n\t\tm_cbMax = cbMax;\r\n\t}\r\n    void SetOrd(Vint32 iOrd)\r\n    {\r\n        *m_piOrd = iOrd;\r\n    }\r\n    Vint32 CbMax()\r\n    {\r\n        return m_cbMax;\r\n    }\r\n\r\nprivate:\r\n\tVint32 *m_piOrd;\r\n\tVint32 m_cbMax;\r\n};\r\n\r\ntemplate <class T>\r\nclass VwelExport StoredProcedureInputParam\r\n{\r\npublic:\r\n\tStoredProcedureInputParam(T value)\r\n\t{\r\n\t\tm_value = value;\r\n\t\tm_isNull = false;\r\n\t}\r\n\tStoredProcedureInputParam(void * /* p */)\r\n\t{\r\n\t\tm_isNull = true;\r\n\t}\r\n\tbool IsNull()\r\n\t{\r\n\t\treturn m_isNull;\r\n\t}\r\n    T GetValue()\r\n\t{\r\n\t\treturn m_value;\r\n\t}\r\n    T* GetRef()\r\n    {\r\n        return &m_value;\r\n    }\r\n    Vuint32 GetSize()\r\n    {\r\n        return (Vuint32)sizeof(m_value);\r\n    }\r\n\r\nprivate:\r\n\tT m_value;\r\n\tbool m_isNull;\r\n};\r\n\r\nclass VwelExport VstoredProcedures\r\n{\r\npublic:");
			foreach (string key in procs.Keys)
			{
				bool flag = false;
				foreach (StoredProcedureParameterInfo item in procs[key])
				{
					if (!(item.Name == "@RequestGuid") && SqlDbTypeToCppVarType(item.DbType, out var _, out var _) == null)
					{
						flag = true;
						break;
					}
				}
				if (flag)
				{
					textWriter.WriteLine("\r\n    // inline void {0} - skipped", key);
					continue;
				}
				textWriter.Write("\r\n    inline void {0}(\r\n        Voledb &voledb", key);
				foreach (StoredProcedureParameterInfo item2 in procs[key])
				{
					if (!(item2.Name == "@RequestGuid"))
					{
						string text = item2.Name.Replace("@", "");
						string dbType2;
						bool bPassByPointer2;
						string arg = SqlDbTypeToCppVarType(item2.DbType, out dbType2, out bPassByPointer2);
						if (item2.Output)
						{
							textWriter.Write("\r\n        ,StoredProcedureOutputParam &param_{0}", text);
						}
						else if (bPassByPointer2)
						{
							textWriter.Write("\r\n        ,const {0}* param_{1}", arg, text);
						}
						else
						{
							textWriter.Write("\r\n        ,StoredProcedureInputParam<{0}> param_{1}", arg, text);
						}
					}
				}
				textWriter.Write("\r\n        )\r\n    {");
				textWriter.WriteLine("\r\n        voledb.SetProc(L\"{0}\");", key);
				foreach (StoredProcedureParameterInfo item3 in procs[key])
				{
					if (!(item3.Name == "@RequestGuid"))
					{
						string arg2 = item3.Name.Replace("@", "");
						string dbType3;
						bool bPassByPointer3;
						string arg3 = SqlDbTypeToCppVarType(item3.DbType, out dbType3, out bPassByPointer3);
						if (item3.Output)
						{
							textWriter.WriteLine("\r\n        param_{0}.SetOrd(voledb.BindOutputParam(param_{0}.CbMax(), {1}));", arg2, dbType3);
						}
						else if (dbType3 == "DBTYPE_BYTES")
						{
							textWriter.WriteLine("\r\n        if (param_{0}.IsNull())\r\n            voledb.BindNullInputParam({1});\r\n        else\r\n            voledb.BindInputParam((param_{0}.GetValue()).pData, (param_{0}.GetValue()).cbData, {1}, VFALSE);", arg2, dbType3, arg3);
						}
						else if (dbType3 == "DBTYPE_DATE")
						{
							textWriter.WriteLine("\r\n        if (param_{0}.IsNull())\r\n            voledb.BindNullInputParam({1});\r\n        else\r\n            voledb.BindInputParam(param_{0}.GetRef(), param_{0}.GetSize(), {1}, VFALSE);", arg2, dbType3, arg3);
						}
						else if (bPassByPointer3)
						{
							textWriter.WriteLine("\r\n        if (param_{0} == NULL)\r\n            voledb.BindNullInputParam({1});\r\n        else\r\n            voledb.BindInputParam(*param_{0});", arg2, dbType3, arg3);
						}
						else
						{
							textWriter.WriteLine("\r\n        if (param_{0}.IsNull())\r\n            voledb.BindNullInputParam({1});\r\n        else\r\n            voledb.BindInputParam(param_{0}.GetValue());", arg2, dbType3, arg3);
						}
					}
				}
				textWriter.WriteLine("\r\n    }");
			}
			textWriter.WriteLine("\r\n};\r\n\r\nextern VwelExport VstoredProcedures vsproc;\r\n\r\n#pragma warning(pop)\r\n");
		}
		using TextWriter textWriter2 = new StreamWriter(File.Open(outputCppFile, FileMode.Create));
		textWriter2.WriteLine("\r\n//--- generated by StoredProcedureInfoGenerator.exe\r\n\r\n#include \"winpch.h\"\r\n#include \"spsprocs.hpp\"\r\n\r\nVwelExport VstoredProcedures vsproc;");
	}

	private static void ParseParameters(SqlSchema schema, string input, List<StoredProcedureParameterInfo> parameters)
	{
		string[] array = input.Split(',');
		foreach (string input2 in array)
		{
			Match match = s_RegexParam.Match(input2);
			if (match.Success)
			{
				string value = match.Groups["name"].Value;
				bool success = match.Groups["output"].Success;
				bool success2 = match.Groups["default"].Success;
				schema.StringToSqlDbType(match.Groups["type"].Value, out var typeName, out var dbType, out var size);
				StoredProcedureParameterInfo item = (schema.CustomTypes.ContainsKey(typeName) ? new StoredProcedureParameterInfo(value, schema.CustomTypes[typeName], success, success2) : ((!schema.TVPs.ContainsKey(typeName)) ? new StoredProcedureParameterInfo(value, dbType, size, success, success2) : new StoredProcedureParameterInfo(value, schema.TVPs[typeName])));
				parameters.Add(item);
			}
		}
	}

	private static string SqlDbTypeToCSVarType(SqlDbType dbtype, out bool bNullable)
	{
		bNullable = true;
		switch (dbtype)
		{
		case SqlDbType.Int:
			return "int";
		case SqlDbType.BigInt:
			return "long";
		case SqlDbType.SmallInt:
			return "short";
		case SqlDbType.TinyInt:
			return "byte";
		case SqlDbType.Bit:
			return "bool";
		case SqlDbType.Float:
			return "double";
		case SqlDbType.UniqueIdentifier:
			return "Guid";
		case SqlDbType.Char:
		case SqlDbType.NChar:
		case SqlDbType.NVarChar:
		case SqlDbType.VarChar:
		case SqlDbType.Xml:
			bNullable = false;
			return "string";
		case SqlDbType.Binary:
		case SqlDbType.VarBinary:
			bNullable = false;
			return "byte[]";
		case SqlDbType.DateTime:
			return "DateTime";
		case SqlDbType.Timestamp:
			return "long";
		case SqlDbType.Variant:
			bNullable = false;
			return "object";
		case SqlDbType.Structured:
			bNullable = false;
			return "DataTable";
		default:
			throw new InvalidOperationException("Unknown type: " + dbtype);
		}
	}

	private static string SqlDbTypeToCppVarType(SqlDbType dbtype, out string dbType, out bool bPassByPointer)
	{
		bPassByPointer = false;
		switch (dbtype)
		{
		case SqlDbType.Int:
			dbType = "DBTYPE_I4";
			return "Vint32";
		case SqlDbType.BigInt:
			dbType = "DBTYPE_I8";
			return "Vint64";
		case SqlDbType.SmallInt:
			dbType = "DBTYPE_I2";
			return "Vint16";
		case SqlDbType.TinyInt:
			dbType = "DBTYPE_I1";
			return "Vbyte";
		case SqlDbType.Bit:
			dbType = "DBTYPE_BOOL";
			return "Vbool";
		case SqlDbType.Float:
			dbType = "DBTYPE_R8";
			return "Vdouble";
		case SqlDbType.UniqueIdentifier:
			dbType = "DBTYPE_GUID";
			bPassByPointer = true;
			return "GUID";
		case SqlDbType.Char:
		case SqlDbType.NChar:
		case SqlDbType.NVarChar:
		case SqlDbType.VarChar:
		case SqlDbType.Xml:
			dbType = "DBTYPE_WSTR";
			return "Vwstring";
		case SqlDbType.Binary:
		case SqlDbType.VarBinary:
			dbType = "DBTYPE_BYTES";
			return "VstoredProcedureBinaryParam";
		case SqlDbType.DateTime:
			dbType = "DBTYPE_DATE";
			return "DATE";
		case SqlDbType.Timestamp:
			dbType = "DBTYPE_I8";
			return "Vint64";
		case SqlDbType.Variant:
			dbType = null;
			return null;
		case SqlDbType.Structured:
			dbType = null;
			return null;
		default:
			throw new InvalidOperationException("Unknown type: " + dbtype);
		}
	}
}
