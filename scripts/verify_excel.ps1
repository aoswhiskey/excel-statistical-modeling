$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$path=Join-Path $root 'outputs\uir1\statistical_modeling.xlsx'
$excel=New-Object -ComObject Excel.Application
try {
 $excel.Visible=$false; $excel.DisplayAlerts=$false
 $book=$excel.Workbooks.Open($path,0,$false)
 $excel.CalculateFullRebuild()
 $base=$book.Worksheets.Item('Summary').Range('D6').Value2
 $source=$book.Worksheets.Item('Summary').Range('C6').Value2
 $model=$book.Worksheets.Item('Model')
 $model.Range('C9').Value2=0.3; $excel.CalculateFullRebuild()
 $changed=$book.Worksheets.Item('Summary').Range('D6').Value2
 if([math]::Abs($base-$changed) -lt 0.00001){throw 'q did not recalculate'}
 $model.Range('C9').ClearContents(); $excel.CalculateFullRebuild()
 if($model.Range('C14').Value2 -ne 'invalid'){throw 'Blank q not detected'}
 $model.Range('C9').Value2=0; $excel.CalculateFullRebuild()
 if($model.Range('C14').Value2 -ne 'invalid'){throw 'Zero q not detected'}
 $model.Range('C9').Value2=0.05; $excel.CalculateFullRebuild()
 if([math]::Abs($book.Worksheets.Item('Summary').Range('D6').Value2-$base) -gt 1e-10){throw 'Restore failed'}
 $input=$book.Worksheets.Item('Inputs');$old=$input.Range('C8').Value2
 $input.Range('C8').Value2=$old+1;$excel.CalculateFullRebuild()
 $changedSource=$book.Worksheets.Item('Summary').Range('C6').Value2
 if([math]::Abs(($changedSource-$source)-1/300) -gt 1e-10){throw 'Source dependency failed'}
 $input.Range('C8').Value2=$old;$excel.CalculateFullRebuild()
 $book.Worksheets.Item('Summary').Activate()
 $book.Save()
 $result=@{status='passed';engine='Microsoft Excel';version=$excel.Version;q_original=0.05;q_changed=0.3;generated_mean_base=$base;generated_mean_changed=$changed;blank_q_detected=$true;zero_q_detected=$true;source_perturbation_detected=$true;inputs_restored=$true}
 [IO.Directory]::CreateDirectory((Join-Path $root 'results'))|Out-Null
 [IO.File]::WriteAllText((Join-Path $root 'results\excel_recalculation.json'),($result|ConvertTo-Json))
 $book.Close($false)
} finally {$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
