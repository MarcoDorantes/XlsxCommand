Describe Component-level-L2XLSX -Tag xlsx {

    Context tab-names {
        BeforeAll {
            $xlsxfile = Get-WorkFile
            $g = Get-Process | select -First 3 | select Id,Name | group Id
            Export-WorksheetXlsx $xlsxfile -Group $g
        }

        AfterAll {
            Clean-WorkFile $xlsxfile
        }

        It tab-default {
            $t = Import-WorksheetXlsx $xlsxfile
            $t | Should -Not -BeNullOrEmpty
        }

        It tablist-count {
            $expected_names = $g.Name -join '|'

            $t = @(Import-WorksheetXlsx $xlsxfile -TabNames)
            $t | Should -Not -BeNullOrEmpty
            $t.Count | Should -Be 3
            $t -join '|' | Should -Be $expected_names
        }

        It tablist-foreach {
            $expected_names = $g.Name -join '|'

            $t = Import-WorksheetXlsx $xlsxfile -TabNames | %{$_}
            $t -join '|'| Should -Be $expected_names
        }

        It tablist-where {
            $expected_count = $g.Length

            $t = Import-WorksheetXlsx $xlsxfile -TabNames | ?{$_.Length -gt 0}
            $t | Should -Not -BeNullOrEmpty
            ($t|measure).Count | Should -Be $expected_count
            @($t).Count | Should -Be $expected_count
        }

        It tablist-selected {
            $t = @(Import-WorksheetXlsx $xlsxfile -TabNames | select -First 2)
            $t | Should -Not -BeNullOrEmpty
            $t | %{$_.GetType().FullName} | sort | Get-Unique | Should -Be 'System.String'
            ($t|measure).Count | Should -Be 2
            $t.Count | Should -Be 2
        }
    }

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

    Context first-skip-last {
        BeforeAll {
            $xlsxfile = Get-WorkFile
            $total_count = 10
            $tabname = [System.IO.Path]::GetFileNameWithoutExtension($xlsxfile)
            $instances = 1..$total_count | %{ [PSCustomObject]@{Id = $_; Name = "name$_" } }
            $instances | Export-WorksheetXlsx $xlsxfile
        }

        AfterAll {
            Clean-WorkFile $xlsxfile
        }

        It first-last-validation {
            { Import-WorksheetXlsx $xlsxfile -first 1 -last 1 } | Should -Throw 'The parameters First and Last cannot be used together. Please specify only one parameter.'
        }

        It first-skip-last {
            $a = @(Import-WorksheetXlsx $xlsxfile -first 1 -skip ($total_count-1))
            $b = @(Import-WorksheetXlsx $xlsxfile -last 1)
            $comp = Compare-Object $a $b -IncludeEqual -Property Id,Name | group SideIndicator | fl Count,Name | Out-String
            $comp_expected = @'
Count : 1
Name  : ==
'@
            $a | Should -Not -BeNullOrEmpty
            $b | Should -Not -BeNullOrEmpty
            $a.Count | Should -Be 1
            $b.Count | Should -Be 1
            $comp.Trim() | Should -Be $comp_expected
        }

        It first-skip {
            $b = @(Import-WorksheetXlsx $xlsxfile -first 1 -skip $total_count)
            $b | Should -BeNullOrEmpty
            $b.Count | Should -Be 0
        }

        It 'Skip and Last as Select-Object' {
            $a = @(Import-WorksheetXlsx $xlsxfile -last 2 -skip ($total_count-1))
            $b = @(Import-WorksheetXlsx $xlsxfile | select -last 2 -skip ($total_count-1))
            $comparison = Compare-Object $a $b -IncludeEqual -Property Id,Name
            $comp = $comparison | group SideIndicator | fl Count,Name | Out-String
            $comp_expected = @'
Count : 1
Name  : ==
'@
            $a | Should -Not -BeNullOrEmpty
            $b | Should -Not -BeNullOrEmpty
            $a.Count | Should -Be 1
            $b.Count | Should -Be 1
            $comp.Trim() | Should -Be $comp_expected
            '{0} {1}' -f $comparison.Id,$comparison.Name | Should -Be '1 name1'
        }

        It first-1 {
            $b = @(Import-WorksheetXlsx $xlsxfile -TabName $tabname -first 1)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | ft | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.String
Name System.String
'@
            $instance_expected = @'
Id Name
-- ----
1  name1
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It last-1-skip-1 {
            $b = @(Import-WorksheetXlsx $xlsxfile -last 1 -skip 1)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | ft | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
Id   System.String
Name System.String
'@
            $instance_expected = @'
Id Name
-- ----
9  name9
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }

        It first-2-skip-2 {
            $b = @(Import-WorksheetXlsx $xlsxfile -first 2 -skip 2)
            $instance = $b | fl Id,Name | Out-String
            $instance_expected = @'
Id   : 3
Name : name3

Id   : 4
Name : name4
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 2
            $instance.Trim() | Should -Be $instance_expected
        }
    }

    Context Header {
        BeforeAll {
            $xlsxfile = Get-WorkFile
            $instances = 1..10 | %{ [PSCustomObject]@{Id = $_; Name = "name$_" } }
            $instances | Export-WorksheetXlsx $xlsxfile
        }

        AfterAll {
            Clean-WorkFile $xlsxfile
        }

        It header-schema {
            class T1 { [string]$H1 }
            { Import-WorksheetXlsx $xlsxfile -Header 'A' -Schema [T1] } | Should -Not -Throw 'The parameters Header and Schema cannot be used together. Please specify only one parameter.'
        }

        It header-schema {
            class T2 { [string]$H1 }
            { Import-WorksheetXlsx $xlsxfile -Header @() -Schema [T2] } | Should -Not -Throw 'The parameters Header and Schema cannot be used together. Please specify only one parameter.'
        }

        It header-schema {
            class T3 { [int]$C1 }
            $instances = @(Import-WorksheetXlsx $xlsxfile -Schema [T3] -first 3)
            $table = @'
C1
--
 1
 2
 3
'@
            ($instances|ft|Out-String).Trim() | Should -Be $table
        }

    It header-schema {
        class E4 { [string]$C1 }
        $instances = @(Import-WorksheetXlsx $xlsxfile -Header @() -Schema [E4] -first 3)
        $all = @'
C1
--
Id
1
2
'@
        ($instances|ft|Out-String).Trim() | Should -Be $all
    }

        It first-1-and-header {
            $b = @(Import-WorksheetXlsx $xlsxfile -Header 'U','D' -first 1)
            $row1 = $b | %{$_.PSObject.Properties} | ft Name,TypeNameOfValue | Out-String
            $instance = $b | fl | Out-String
            $row1_expected = @'
Name TypeNameOfValue
---- ---------------
U    System.String
D    System.String
'@
            $instance_expected = @'
U : Id
D : Name
'@
            $b | Should -Not -BeNullOrEmpty
            $b.Count | Should -Be 1
            $row1.Trim() | Should -Be $row1_expected
            $instance.Trim() | Should -Be $instance_expected
        }
    }

    It l2xlsx {
        class Entry1{ $Id; $Name; Entry1(){} Entry1($x,$n){ $this.Id=$x; $this.Name=$n }}
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $aa=@( [Entry1]::new(123,'name1'), [Entry1]::new('xyz','name2') )
        $aa | Export-WorksheetXlsx $file -DataType 'Number','String' -WarningAction SilentlyContinue -WarningVariable w1
        Test-Path $file|Should -BeTrue
        $r=@(Import-WorksheetXlsx $file -WarningAction SilentlyContinue -WarningVariable w2)
        $OpenXMLwarn="[Cell contents have invalid value 'xyz' for type 'Number'.] at Part: /xl/worksheets/sheet1.xml Path: /x:worksheet[1]/x:sheetData[1]/x:row[3]/x:c[1] Node: DocumentFormat.OpenXml.Spreadsheet.Cell"

        $w1 | Should -Not -BeNullOrEmpty
        $w1.Count | Should -Be 1
        $w1[0].GetType().FullName | Should -Be 'System.Management.Automation.WarningRecord'
        $w1[0].Message | Should -Be $OpenXMLwarn
        $w2 | Should -Not -BeNullOrEmpty
        $w2.Count | Should -Be 1
        $w2[0].GetType().FullName | Should -Be 'System.Management.Automation.WarningRecord'
        $w2[0].Message | Should -Be $OpenXMLwarn
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag{$Name;$ID; Tag($n,$x){$this.Name=$n;$this.ID=$x}}
        $g=1..5|%{[Tag]::new("name$_",$_)}|group ID
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Group $g
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be '1|2|3|4|5'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name4|name5'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag{$Name;$ID; Tag($n,$x){$this.Name=$n;$this.ID=$x}}
        $tags=1..3|%{[Tag]::new("name$_",$_)}
        $g1=$tags|group ID
        $g2=$tags|group Name
        $gg=@($g1,$g2)
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Group $gg
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be '1|2|3|name1|name2|name3'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name1|name2|name3'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag{$Name;$ID; Tag($n,$x){$this.Name=$n;$this.ID=$x}}
        $tags=1..3|%{[Tag]::new("name$_",$_)}
        $g1=$tags|group ID
        $g2=$tags|group Name
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Group $g1,$g2
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be '1|2|3|name1|name2|name3'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name1|name2|name3'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        $Product2Source = @'
public class Product2
{
  public byte Id { get; set; }
  public decimal Metric { get; set; }
  public Product2() {Id=128; Metric=0.083299999999999999M;}
}
public class Product2B
{
  public byte Id { get; set; }
  public decimal Metric { get; set; }
}
'@
        $module_path = Split-Path (Get-Module XlsxCommand | select -expand Path)
        $assemblies = @(
            Join-Path $module_path 'IllyumL2T.Core.dll'
            Join-Path $module_path 'netstandard.dll'
        )
        Add-Type -TypeDefinition $Product2Source -ReferencedAssemblies $assemblies
        $p=@([Product2]::new())
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $fil2=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $p|Export-WorksheetXlsx $file
        Import-WorksheetXlsx $file -Schema [Product2B]|Export-WorksheetXlsx $fil2
        $t=Import-WorksheetXlsx $fil2 -Schema [Product2B]
        $t.GetType().Name | Should -Be 'Product2B'
        $t.Id | Should -Be 128
        [decimal]$m = [System.Decimal]::Parse('0.083299999999999999')
        $t.Metric | Should -Be $m
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
        ls $fil2|rm -Force
        Test-Path $fil2|Should -BeFalse
    }

    It l2xlsx {
        class Record1{[char]$Id;[bool]$Flag; Record1(){} Record1($c,$b){$this.Id=$c; $this.Flag=$b}}
        $r=@([Record1]::new('A',$true),[Record1]::new('z',1))
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $r|Export-WorksheetXlsx $file
        $t=Import-WorksheetXlsx $file -Schema [Record1]
        $t|%{$_.GetType().Name}|sort -Stable|Get-Unique|Should -Be 'Record1'
        $t[0].Id | Should -Be 'A'
        $t[1].Id | Should -Be 'z'
        $t[0].Flag | Should -BeTrue
        $t[1].Flag | Should -BeTrue
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag2{$Name;$ID; Tag2($n,$x){$this.Name=$n;$this.ID=$x}}
        $tags1=1..3|%{[Tag2]::new("name$_",$_)}
        $tags2=4..6|%{[Tag2]::new("name$_",$_)}
        $t1=[System.Management.Automation.OrderedHashtable]::new()
        $t1.Tags1=$tags1
        $t1.Tags2=$tags2
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Tabular $t1
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be 'Tags1|Tags2'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name4|name5|name6'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag3{$Name;$ID; Tag3($n,$x){$this.Name=$n;$this.ID=$x}}
        $tags1=1..2|%{[Tag3]::new("name$_",$_)}
        $tags2=3..4|%{[Tag3]::new("name$_",$_)}
        $tags3=5..6|%{[Tag3]::new("name$_",$_)}
        $t1=[System.Management.Automation.OrderedHashtable]::new()
        $t1.Tags1=$tags1
        $t1.Tags2=$tags2
        $t2=[System.Management.Automation.OrderedHashtable]::new()
        $t2.Tags3=$tags3
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Tabular $t1,$t2
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be 'Tags1|Tags2|Tags3'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name4|name5|name6'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag2{$Name;$ID; Tag2($n,$x){$this.Name=$n;$this.ID=$x}}
        $tags1=1..3|%{[Tag2]::new("name$_",$_)}
        $tags2=4..6|%{[Tag2]::new("name$_",$_)}
        $t1=[ordered]@{Tags1=$tags1; Tags2=$tags2}
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Tabular $t1
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be 'Tags1|Tags2'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name4|name5|name6'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag3{$Name;$ID; Tag3($n,$x){$this.Name=$n;$this.ID=$x}}
        $tags1=1..2|%{[Tag3]::new("name$_",$_)}
        $tags2=3..4|%{[Tag3]::new("name$_",$_)}
        $tags3=5..6|%{[Tag3]::new("name$_",$_)}
        $t1=[ordered]@{Tags1=$tags1; Tags2=$tags2}
        $t2=[ordered]@{Tags3=$tags3}
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Tabular $t1,$t2
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be 'Tags1|Tags2|Tags3'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name4|name5|name6'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        class Tag4{$Name;$ID; Tag4($n,$x){$this.Name=$n;$this.ID=$x}}
        $tags1=1..2|%{[Tag4]::new("name$_",$_)}
        $tags2=3..4|%{[Tag4]::new("name$_",$_)}
        $tags3=5..6|%{[Tag4]::new("name$_",$_)}
        $t1=[PSCustomObject]@{Tags1=$tags1; Tags2=$tags2}
        $t2=[PSCustomObject]@{Tags3=$tags3}
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Tabular $t1,$t2
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be 'Tags1|Tags2|Tags3'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name4|name5|name6'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        $tags1=1..2|%{[PSCustomObject]@{Name="name$_"; ID=$_}}
        $tags2=3..4|%{[PSCustomObject]@{Name="name$_"; ID=$_}}
        $tags3=5..6|%{[PSCustomObject]@{Name="name$_"; ID=$_}}
        $t1=[PSCustomObject]@{Tags1=$tags1; Tags2=$tags2}
        $t2=[PSCustomObject]@{Tags3=$tags3}
        $file=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        Export-WorksheetXlsx $file -Tabular $t1,$t2
        $r=Import-WorksheetXlsx $file -TabNames
        $t=$r|%{Import-WorksheetXlsx $file -TabName $_}

        $r -join '|' | Should -Be 'Tags1|Tags2|Tags3'
        $t.Name -join '|' | Should -Be 'name1|name2|name3|name4|name5|name6'
        ls $file|rm -Force
        Test-Path $file|Should -BeFalse
    }

    It l2xlsx {
        $file1=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $file2=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $x=1..3|%{@{ID='00{0}' -f $_;N=$_}}
        $x|Export-WorksheetXlsx $file1
        $x|Export-WorksheetXlsx $file2 -TryConvertToNumberFoundAsText
        $r1=Import-WorksheetXlsx $file1 -AsRawCellData|group DataTypeHint|%{"$($_.Count)|$($_.Name)"}|Join-String -Separator ','
        $r2=Import-WorksheetXlsx $file2 -AsRawCellData|group DataTypeHint|%{"$($_.Count)|$($_.Name)"}|Join-String -Separator ','

        ls $file1|rm -Force
        Test-Path $file1|Should -BeFalse
        ls $file2|rm -Force
        Test-Path $file2|Should -BeFalse

        $r1 | Should -Be '8|String'
        $r2 | Should -Be '6|Number,2|String'
    }

    It l2xlsx {
        $read1_expected = @'
DataTypeHint DefaultSelected
------------ ---------------
String       ID
String       N
String       id1
Number       
String       id2
             
String       id3
Number       123
'@
        $read2_expected = @'
DataTypeHint DefaultSelected
------------ ---------------
String       ID
String       N
String       id1
String       
String       id2
             
String       id3
Number       123
'@
        $file1=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $file2=Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
        $x=@([ordered]@{ID='id1';N=''},[ordered]@{ID='id2';N=$null},[ordered]@{ID='id3';N=123})
        $x|Export-WorksheetXlsx $file1 -DataType String,Number -WarningAction SilentlyContinue -WarningVariable export_warn
        $x|Export-WorksheetXlsx $file2 -DataType String,Number -ChangeMissingNumberToStringType
        $r1=Import-WorksheetXlsx $file1 -AsRawCellData -WarningAction SilentlyContinue -WarningVariable import_warn|ft DataTypeHint,DefaultSelected|Out-String
        $r2=Import-WorksheetXlsx $file2 -AsRawCellData|ft DataTypeHint,DefaultSelected|Out-String

        ls $file1|rm -Force
        Test-Path $file1|Should -BeFalse
        ls $file2|rm -Force
        Test-Path $file2|Should -BeFalse

        $export_warn -match "Cell contents have invalid value '' for type 'Number'" | Should -BeTrue
        $import_warn -match "Cell contents have invalid value '' for type 'Number'" | Should -BeTrue
        $r1.Trim() | Should -Be $read1_expected
        $r2.Trim() | Should -Be $read2_expected
    }
}