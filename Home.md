# Overview

Welcome to the TableSync wiki!

TableSync is a set of two components to synchronize data between Microsoft SQL Server and Excel files in OpenXML format (xlsx).

The two components are:
* TableSync - a .NET Standard Library to work as component in other programs.
* tsync - a .NET Core Global Tool to work at the commandline.

You can use them in two directions:

* You can *download* data from SQL databases into workbooks. In this direction TableSync / tsync work as Excel-based report generator.
* In simple use cases you can *upload* workbook data into SQL databases. In this direction TableSync / tsync work as Excel-based data entry tool.  

## Installation

Regardless of whether you want to start with the library or with the global tool: The starting point is nuget.org:

* [Install .NET Standard Library TableSync from nuget.org](https://www.nuget.org/packages/TableSync)
* [Install .NET Core Global Tool TableSync.Cli / tsync from nuget.org](https://www.nuget.org/packages/TableSync.CLi)

## Getting started with TableSync.Cli / tsync

Here ist a *Getting started* for TableSync.Cli / tsync using the Powershell syntax.

First set some variables:

```
$connectionString = "Server=(localdb)\MSSqlLocalDb;Database=SampleDatabase;Trusted_Connection=True;ConnectRetryCount=0"
$tableNames = "Table1,Table2"
$workbookFileName = "Test.xlsx"
```
Replace $connectionString and $tableNames with data from your database. Set $workbookFileName to the full file name of a new workbook. The syntax for $tableNames assumes the dbo scheme in your database. If you use other schemes, prefix the table names with the scheme name and the underscore character. For example:

```
$tableNames = "Scheme1_Table1,Scheme1_Table2,Scheme2_Table3"
```

With this the following covers the installation and first steps with *tsync*.

```
# installation of tsync
dotnet tool install --global TableSync.Cli --version 1.0.0-rc.2

# exploring the verbs of tsync
tsync --help

# exploring the verb download
tsync download --help

# a simple download
tsync download -c $connectionString -w $workbookFileName -n $tableNames

# explore the resulting workbook
Start-Process $workbookFileName

# explore the verb embed
tsync embed --help

# embed synchronisation data into the workbook
tsync embed -c $connectionString -w $workbookFileName -n $tableNames -f

# explore the workbook again
Start-Process $workbookFileName

# download using embedded synchronisation data
tsync download -c $connectionString -w $workbookFileName
```

When you browse the created workbook, you will notice that tsync uses the table names to get the data and to name the ranges containing the data. This is a useful convention for many use cases. It get's problematic if you have schemes and tables with special characters, especially the underscore. If you have SQL identifiers of this kind you can't use the simple -n|--TableNames notation. You have to use the option -d|--SyncDefinitionFileName instead.

You can edit the workbook: Introduce formatting or move the named ranges around. Running *tsync download* again will update the data at the new locations.

## Getting Started with TableSync

To start with TableSync you need Visual Studio IDE or Code, configured to use nuget packages from nuget.org.

At the moment the project TableSync is in an early stage. Therefore you have to "Include Prerelease" when searching for "TableSync" in the Nuget installation dialog of Visual Studio IDE.

TableSync is a multi-targeted .NET Standard library. Currently it targets .NET Standard, Version 2.0 and 2.1. 

Here is a short C# snippet showing a simple download.
```
var application = new Application();
var workbookFilename = Path.Combine(context.Config.DownloadPath, "DirectDownload.xlsx");
using (var workbook = application.CreateOrOpen(workbookFilename))
{
    workbook.Download(context.Config.ConnectionStringOrName, context.Config.TableNames);
    workbook.Save();
}
```
The snippet is from the project TableSync.Samples in the [TableSync repository on github.com](https://github.com/dibrosoft/TableSync). The project contains more samples and will grow with time. At the moment this project is, besides this text, the main source for documentation.

## Contribution

This project is in his early stage with a limited number of invited users. Please wait with your contribution until the first stable version is available.

## License

The project is licensed under the MIT License.
