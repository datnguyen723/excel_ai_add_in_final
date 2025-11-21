import React from 'react';
import { BarChart, Bar, LineChart, Line, PieChart, Pie, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, Cell } from 'recharts';
import type { ChartData } from '../types';

interface ChartRendererProps {
  chartData: ChartData;
}

const COLORS = ['#0088FE', '#00C49F', '#FFBB28', '#FF8042', '#8884d8', '#82ca9d'];

export const ChartRenderer: React.FC<ChartRendererProps> = ({ chartData }) => {
  const { type, data, categoryKey, dataKeys } = chartData;

  const renderChart = () => {
    switch (type) {
      case 'bar':
        return (
          <BarChart data={data}>
            <CartesianGrid strokeDasharray="3 3" />
            <XAxis dataKey={categoryKey} style={{ fontFamily: 'sans-serif' }} />
            <YAxis style={{ fontFamily: 'sans-serif' }} />
            <Tooltip wrapperStyle={{ fontFamily: 'sans-serif' }} />
            <Legend wrapperStyle={{ fontFamily: 'sans-serif' }} />
            {dataKeys.map((key, index) => (
              <Bar key={key} dataKey={key} fill={COLORS[index % COLORS.length]} />
            ))}
          </BarChart>
        );
      case 'line':
        return (
          <LineChart data={data}>
            <CartesianGrid strokeDasharray="3 3" />
            <XAxis dataKey={categoryKey} style={{ fontFamily: 'sans-serif' }} />
            <YAxis style={{ fontFamily: 'sans-serif' }} />
            <Tooltip wrapperStyle={{ fontFamily: 'sans-serif' }} />
            <Legend wrapperStyle={{ fontFamily: 'sans-serif' }} />
            {dataKeys.map((key, index) => (
              <Line key={key} type="monotone" dataKey={key} stroke={COLORS[index % COLORS.length]} />
            ))}
          </LineChart>
        );
      case 'pie':
        // For Pie chart, we assume the first dataKey is the value.
        const valueKey = dataKeys[0];
        return (
          <PieChart>
            <Pie
              data={data}
              cx="50%"
              cy="50%"
              labelLine={false}
              outerRadius={120}
              fill="#8884d8"
              dataKey={valueKey}
              nameKey={categoryKey}
              // Fix: The 'percent' prop from recharts can be undefined. Coalesce to 0 to prevent type errors during multiplication.
              label={({ name, percent }) => `${name} ${((percent || 0) * 100).toFixed(0)}%`}
            >
              {data.map((entry, index) => (
                <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
              ))}
            </Pie>
            <Tooltip wrapperStyle={{ fontFamily: 'sans-serif' }} />
            <Legend wrapperStyle={{ fontFamily: 'sans-serif' }} />
          </PieChart>
        )
      default:
        return <div className="text-red-500">Loại biểu đồ không được hỗ trợ: {type}</div>;
    }
  };

  return (
    <div style={{ width: '100%', height: 400 }}>
      <ResponsiveContainer>
        {renderChart()}
      </ResponsiveContainer>
    </div>
  );
};