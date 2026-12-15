Describe Integration-level-L2XLSX -Tag xlsx {

    Context XLSX-validation {
        BeforeAll {
            $xlsxfile = "$PSScriptRoot\case\ServicesByStatusAndProcesses.xlsx"
        }

        It validation-warning {
            $expected_warn = @"
[The attribute 'rgb' has invalid value 'FFFF00'. The actual length according to data type 'hexBinary' is not equal to the specified length. The expected length is 4.] at Part: /xl/styles.xml Path: /x:styleSheet[1]/x:fills[1]/x:fill[2]/x:patternFill[1]/x:fgColor[1] Node: DocumentFormat.OpenXml.Spreadsheet.ForegroundColor
"@
            $b = Import-WorksheetXlsx $xlsxfile -TabNames -WarningAction SilentlyContinue -WarningVariable warn
            $warn | Should -Not -BeNullOrEmpty
            $warn.Count | Should -Be 1
            $warn[0].GetType().FullName | Should -Be 'System.Management.Automation.WarningRecord'
            $warn[0].Message | Should -Be $expected_warn
        }

        It validation-warning-suppressed {
            $b = Import-WorksheetXlsx $xlsxfile -TabNames -SkipExcelValidator -WarningAction SilentlyContinue -WarningVariable warn
            $warn | Should -BeNullOrEmpty
        }
    }

    Context tab-selected {
        BeforeAll {
            $xlsxfile = "$PSScriptRoot\case\ServicesByStatusAndProcesses.xlsx"
        }

        It default-tab-selected-row-1 {
            $t = @(Import-WorksheetXlsx $xlsxfile -SkipExcelValidator)
            $process = $t | select -first 1 | fl | Out-String
            $process_expected = @'
Id   : 1312
Name : AggregatorHost
CPU  :
'@
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 3
            $process.Trim() | Should -Be $process_expected
        }

        It default-tab-selected-schema-row-1 {
            $t = @(Import-WorksheetXlsx $xlsxfile -SkipExcelValidator)
            $row1 = $t | select -first 1 | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.String
Name System.String
CPU  System.Object
'@
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 3
            $row1.Trim() | Should -Be $row1_expected
        }

        It default-tab-selected-schema-row-1 {
            class ProcessSchema0
            {
                [int]$Id
                [string]$Name
                [double]$CPU
            }

            $t = @(Import-WorksheetXlsx $xlsxfile -Schema [ProcessSchema0] -SkipExcelValidator)
            $proc1 = $t | select -first 1
            $row1 = $proc1 | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.Double
'@
            $process = $proc1 | fl | Out-String
            $process_expected = @'
Id   : 1312
Name : AggregatorHost
CPU  : 0
'@
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 3
            $row1.Trim() | Should -Be $row1_expected
            $process.Trim() | Should -Be $process_expected
        }

        It default-tab-selected-schema-row-1 {
            class ProcessSchema1
            {
                [int]$Id
                [string]$Name
                [System.Nullable[double]]$CPU
            }

            $t = @(Import-WorksheetXlsx $xlsxfile -Schema [ProcessSchema1] -SkipExcelValidator)
            $proc1 = $t | select -first 1
            $row1 = $proc1 | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.Nullable`1[[System.Double, System.Private.CoreLib, Version=11.0.0.0, Culture=neutral, PublicKeyToken=7cec85d7bea7798e]]
'@
            $process = $proc1 | fl | Out-String
            $process_expected = @'
Id   : 1312
Name : AggregatorHost
CPU  :
'@
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 3
            $row1.Trim() | Should -Be $row1_expected
            $process.Trim() | Should -Be $process_expected
        }

        It default-tab-selected-schema-row-N {
            $t = @(Import-WorksheetXlsx $xlsxfile -SkipExcelValidator)
            $row1 = $t | select -last 1 | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.String
Name System.String
CPU  System.String
'@
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 3
            $row1.Trim() | Should -Be $row1_expected
        }

        It default-tab-selected-schema-row-N {
            class ProcessSchema2
            {
                [int]$Id
                [string]$Name
                [string]$CPU
            }

            $t = @(Import-WorksheetXlsx $xlsxfile -Schema [ProcessSchema2] -SkipExcelValidator)
            $rowN = $t | select -last 1 | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $rowN_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.String
'@
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 3
            $rowN.Trim() | Should -Be $rowN_expected
        }

        It tab-selected-schema-row-1 {
            $t = @(Import-WorksheetXlsx $xlsxfile -TabName 'Running' -first 1 -SkipExcelValidator)
            $row1 = $t | select -first 1 | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $row1_expected = @'
Name    TypeNameOfValue
----    ---------------
Service System.String
Type    System.String
Status  System.String
'@
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
        }
    }

    Context Header {
        BeforeAll {
            $xlsxfile = "$PSScriptRoot\case\1or1rk2o.xlsx"
        }

        It headcount-mismatch {
            $b = @(Import-WorksheetXlsx $xlsxfile)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
E1   System.String
E2   System.Object
E3   System.String
'@
            $instance_expected = @'
E1 : A
E2 : 
E3 : C
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It headcount-mismatch {
            $b = @(Import-WorksheetXlsx $xlsxfile -Header 'W','X','Y','Z' -first 1)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
W    System.String
X    System.String
Y    System.String
Z    System.Object
'@
            $instance_expected = @'
W : E1
X : E2
Y : E3
Z :
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It headcount-mismatch {
            $b = @(Import-WorksheetXlsx $xlsxfile -Header 'W','X','Y','Z' -last 1)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
W    System.String
X    System.Object
Y    System.String
Z    System.String
'@
            $instance_expected = @'
W : A
X : 
Y : C
Z : D
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }
    }

    Context Header {
        BeforeAll {
            $xlsxfile = "$PSScriptRoot\case\2xxhjmle.xlsx"
        }

        It headcount-mismatch {
            $b = @(Import-WorksheetXlsx $xlsxfile)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
E1   System.String
E2   System.Object
E3   System.String
E4   System.Object
'@
            $instance_expected = @'
E1 : A
E2 : 
E3 : C
E4 :
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It headcount-mismatch {
            $b = @(Import-WorksheetXlsx $xlsxfile -Header 'W','X','Y','Z' -last 1)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
W    System.String
X    System.Object
Y    System.String
Z    System.Object
'@
            $instance_expected = @'
W : A
X : 
Y : C
Z :
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }
    }

    Context Header {
        BeforeAll {
            $xlsxfile = "$PSScriptRoot\case\ProductCatalog.xlsx"
        }

        It skip-non-header {
            $p = Import-WorksheetXlsx $xlsxfile -First 1
            $prod = $p | fl | Out-String
            $prod_expected = @'
Code        : 1
Description : PRODUCT1
Lastcost    : 90.26
Averagecost : 90.26
Optimal     : 6
Netrevenue  : 2
Balance     : 6
Requested   : 0
Torequest   : 
Supplier    : 
Frontprice  : 90.26
Supplierid  : 0
'@
            $p | Should -Not -BeNullOrEmpty
            $p.Count | Should -Be 1
            $prod.Trim() | Should -Be $prod_expected
        }

        It show-non-header {
            $p = Import-WorksheetXlsx $xlsxfile -First 1 -UseDefaultNameForUnspecifiedHeader -WarningAction SilentlyContinue -WarningVariable warn
            $prod = $p | fl | Out-String
            $prod_expected = @'
H1          : 
Code        : 1
Description : PRODUCT1
Lastcost    : 90.26
Averagecost : 90.26
Optimal     : 6
Netrevenue  : 2
Balance     : 6
Requested   : 0
Torequest   : 
Supplier    : 
Frontprice  : 90.26
Supplierid  : 0
'@
            $p | Should -Not -BeNullOrEmpty
            $p.Count | Should -Be 1
            $prod.Trim() | Should -Be $prod_expected
            $warn -match 'One or more headers were not specified. Default names starting with "H" have been used in place of any missing headers.' | Should -BeTrue
        }
    }

    Context schema-based {
        BeforeAll {
            $xlsxfile = "$PSScriptRoot\case\Historic-HashID-Utilization.xlsx"
        }

        It default-type {
            $b = @(Import-WorksheetXlsx $xlsxfile -first 1)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instace = $b | fl | Out-String
            $row1_expected = @'
Name   TypeNameOfValue
----   ---------------
Date   System.String
HashID System.String
Count  System.String
'@
            $instace_expected = @'
Date   : 45188
HashID : 0
Count  : 8
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instace.Trim() | Should -Be $instace_expected
        }

        It schema {
            class HashCount{[DateTime]$Date;[System.Byte]$HashID;[System.UInt64]$Count}
            $b = @(Import-WorksheetXlsx $xlsxfile -Schema [HashCount] -first 1 -skip 2)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name   TypeNameOfValue
----   ---------------
Date   System.DateTime
HashID System.Byte
Count  System.UInt64
'@
            $instance_expected = @'
Date   : 9/19/2023 12:00:00 AM
HashID : 13
Count  : 12
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It ignore-property-type {
            class HashCount{[DateTime]$Date;[System.ComponentModel.DataAnnotations.Schema.NotMapped()][System.Byte]$HashID;[System.UInt64]$Count}
            $b = @(Import-WorksheetXlsx $xlsxfile -Schema [HashCount] -first 1 -skip 2)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name   TypeNameOfValue
----   ---------------
Date   System.DateTime
HashID System.Byte
Count  System.UInt64
'@
            $instance_expected = @'
Date   : 9/19/2023 12:00:00 AM
HashID : 0
Count  : 12
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It ignore-property-type {
            class HashCount{[System.ComponentModel.DataAnnotations.Schema.NotMapped()][DateTime]$Date;[System.Byte]$HashID;[System.UInt64]$Count}
            $b = @(Import-WorksheetXlsx $xlsxfile -Schema [HashCount] -first 1 -skip 2)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name   TypeNameOfValue
----   ---------------
Date   System.DateTime
HashID System.Byte
Count  System.UInt64
'@
            $instance_expected = @'
Date   : 1/1/0001 12:00:00 AM
HashID : 13
Count  : 12
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }
    }

    Context schema-based {
        BeforeAll {
            $xlsxfile = "$PSScriptRoot\case\ServicesByStatusAndProcesses.xlsx"
        }

        It schema {
            class ProcessState1{[int]$Id;[string]$Name;[string]$CPU}
            $b = @(Import-WorksheetXlsx $xlsxfile -Schema [ProcessState1] -skip 2 -SkipExcelValidator)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.String
'@
            $instance_expected = @'
Id   : 13028
Name : audiodg
CPU  : 2.71875
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It schema {
            class ProcessState2{[int]$Id;[string]$Name;[int]$CPU}
            $b = @(Import-WorksheetXlsx $xlsxfile -Schema [ProcessState2] -skip 2 -WarningAction SilentlyContinue -WarningVariable w -SkipExcelValidator)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.Int32
'@
            $instance_expected = @'
Id   : 13028
Name : audiodg
CPU  : 0
'@
            $w | Should -Not -BeNullOrEmpty
            $w.Count | Should -Be 1
            $w[0].GetType().FullName | Should -Be 'System.Management.Automation.WarningRecord'
            $w[0].Message | Should -Be 'CPU: Unparsable System.Int32 >>> 2.71875'
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It schema {
            class ProcessState3{[int]$Id;[string]$Name;[System.Nullable[double]]$CPU}
            $b = @(Import-WorksheetXlsx $xlsxfile -Schema [ProcessState3] -skip 1 -first 1 -SkipExcelValidator)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.Nullable`1[[System.Double, System.Private.CoreLib, Version=11.0.0.0, Culture=neutral, PublicKeyToken=7cec85d7bea7798e]]
'@
            $instance_expected = @'
Id   : 2660
Name : AppHelperCap
CPU  :
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It schema {
            $ProcessState4Source = @'
public class ProcessState4
{
    public int Id { get; set; }

    public string Name { get; set; }

    [IllyumL2T.Core.ParseBehavior(NumberStyle = System.Globalization.NumberStyles.Number)]
    public double CPU { get; set; }
}
'@
            $module_path = Split-Path (Get-Module XlsxCommand | select -expand Path)
            $assemblies = @(
                Join-Path $module_path 'IllyumL2T.Core.dll'
                Join-Path $module_path 'netstandard.dll'
            )
            Add-Type -TypeDefinition $ProcessState4Source -ReferencedAssemblies $assemblies
            $p = Import-WorksheetXlsx $xlsxfile -Last 3 -Schema [ProcessState4] -SkipExcelValidator
            $row1 = $p | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $proc = $p | ft | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.Double
Id   System.Int32
Name System.String
CPU  System.Double
Id   System.Int32
Name System.String
CPU  System.Double
'@
            $proc_expected = @'
Id Name            CPU
   -- ----            ---
 1312 AggregatorHost 0.00
 2660 AppHelperCap   0.00
13028 audiodg        2.72
'@
            $p | Should -Not -BeNullOrEmpty
            $p.Count | Should -Be 3
            $row1.Trim() | Should -Be $row1_expected
            $proc.Trim() | Should -Be $proc_expected
        }

        It schema {
            $ProcessState5Source = @'
public class ProcessState5
{
  public int Id { get; set; }

  public string Name { get; set; }

  [IllyumL2T.Core.ParseBehavior(NumberStyle = System.Globalization.NumberStyles.Number)]
  public double? CPU { get; set; }
}
'@
            $module_path = Split-Path (Get-Module XlsxCommand | select -expand Path)
            $assemblies = @(
                Join-Path $module_path 'IllyumL2T.Core.dll'
                Join-Path $module_path 'netstandard.dll'
            )
            Add-Type -TypeDefinition $ProcessState5Source -ReferencedAssemblies $assemblies
            $p = Import-WorksheetXlsx $xlsxfile -Last 3 -Schema [ProcessState5] -SkipExcelValidator
            $row1 = $p | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $proc = $p | ft | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.Int32
Name System.String
CPU  System.Nullable`1[[System.Double, System.Private.CoreLib, Version=11.0.0.0, Culture=neutral, PublicKeyToken=7cec85d7bea7798e]]
Id   System.Int32
Name System.String
CPU  System.Nullable`1[[System.Double, System.Private.CoreLib, Version=11.0.0.0, Culture=neutral, PublicKeyToken=7cec85d7bea7798e]]
Id   System.Int32
Name System.String
CPU  System.Nullable`1[[System.Double, System.Private.CoreLib, Version=11.0.0.0, Culture=neutral, PublicKeyToken=7cec85d7bea7798e]]
'@
            $proc_expected = @'
Id Name           CPU
   -- ----           ---
 1312 AggregatorHost 
 2660 AppHelperCap   
13028 audiodg        2.72
'@
            $p | Should -Not -BeNullOrEmpty
            $p.Count | Should -Be 3
            $row1.Trim() | Should -Be $row1_expected
            $proc.Trim() | Should -Be $proc_expected
        }
    }
}