import { Component } from '@angular/core';
import * as XLSX from 'xlsx';
import { ChartConfiguration } from 'chart.js';
import { BaseChartDirective } from 'ng2-charts';

@Component({
  selector: 'app-excel-chart',
  standalone: true,
  imports: [BaseChartDirective],
  templateUrl: './excel-chart.component.html',
  styleUrls: ['./excel-chart.component.css']
})
export class ExcelChartComponent {
  chartData: ChartConfiguration<'bar'>['data'] = {
    labels: [],
    datasets: []
  };

  chartOptions: ChartConfiguration<'bar'>['options'] = {
    responsive: true,
    plugins: {
      legend: { position: 'bottom' }
    },
    scales: {
      x: { stacked: true },
      y: { stacked: true },
    }
  };

  onFileChange(evt: any) {
    const target: DataTransfer = <DataTransfer>(evt.target);
    if (!target.files || target.files.length !== 1) return;

    const reader: FileReader = new FileReader();
    reader.onload = (e: any) => {
      const wb: XLSX.WorkBook = XLSX.read(e.target.result, { type: 'binary' });
      const ws: XLSX.WorkSheet = wb.Sheets[wb.SheetNames[0]];
      const jsonData: any[] = XLSX.utils.sheet_to_json(ws);

      if (!jsonData || jsonData.length === 0) {
        this.chartData = { labels: [], datasets: [] };
        return;
      }

      const months = Object.keys(jsonData[0]).filter(k => k !== 'Navn');
      const labels = jsonData.map(row => row['Navn'] ?? '');

      const datasets = months.map((month, i) => ({
        label: month,
        data: jsonData.map(row => Number(row[month]) || 0),
        backgroundColor: this.getColor(i),
      }));

      this.chartData = { labels, datasets };
    };
    reader.readAsBinaryString(target.files[0]);
  }

  getColor(index: number): string {
    const colors = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'];
    return colors[index % colors.length];
  }
}
