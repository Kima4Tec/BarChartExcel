import { Component } from '@angular/core';
import { RouterOutlet } from '@angular/router';
import { ExcelChartComponent } from "./excel-chart.component/excel-chart.component";

@Component({
  selector: 'app-root',
  imports: [RouterOutlet, ExcelChartComponent],
  templateUrl: './app.html',
  styleUrl: './app.css'
})
export class App {
  protected title = 'BarChartExcel';
}
