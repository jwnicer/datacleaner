"use client";

import type { FC } from 'react';
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { Tooltip, TooltipContent, TooltipProvider, TooltipTrigger } from "@/components/ui/tooltip";
import { AlertTriangle } from "lucide-react";
import type { ColumnConfig, DataRow, DataType, Issue } from '@/lib/data-doctor/types';
import { ColumnHeader } from './column-header';

interface DataTableProps {
  data: DataRow[];
  columns: ColumnConfig[];
  issues: Issue[];
  onDataTypeChange: (columnId: string, dataType: DataType) => void;
  onEditRules: (column: ColumnConfig) => void;
}

const getIssuesForCell = (rowIndex: number, columnName: string, issues: Issue[]) => {
  return issues.filter(issue => issue.rowIndex === rowIndex && issue.column === columnName);
};

export const DataTable: FC<DataTableProps> = ({ data, columns, issues, onDataTypeChange, onEditRules }) => {
  return (
    <TooltipProvider>
      <div className="w-full overflow-x-auto rounded-md border">
        <Table>
          <TableHeader>
            <TableRow className="bg-muted/50 hover:bg-muted/50">
              <TableHead className="w-16 text-center font-bold">Row</TableHead>
              {columns.map((col) => (
                <TableHead key={col.id} className="min-w-[250px]">
                  <ColumnHeader
                    column={col}
                    onDataTypeChange={onDataTypeChange}
                    onEditRules={onEditRules}
                  />
                </TableHead>
              ))}
            </TableRow>
          </TableHeader>
          <TableBody>
            {data.map((row, rowIndex) => (
              <TableRow key={rowIndex}>
                <TableCell className="text-center text-muted-foreground font-mono">{rowIndex + 1}</TableCell>
                {columns.map((col) => {
                  const cellIssues = getIssuesForCell(rowIndex, col.name, issues);
                  const hasIssues = cellIssues.length > 0;
                  const cellValue = row[col.name];

                  const cellContent = (
                    <span className="font-mono text-sm">{cellValue === null ? 'NULL' : cellValue === undefined ? 'N/A' : String(cellValue)}</span>
                  );

                  return (
                    <TableCell
                      key={`${rowIndex}-${col.id}`}
                      className={hasIssues ? "bg-destructive/10" : ""}
                    >
                      {hasIssues ? (
                        <Tooltip delayDuration={100}>
                          <TooltipTrigger>
                            <div className="flex items-center justify-between gap-2">
                              {cellContent}
                              <AlertTriangle className="h-4 w-4 text-destructive shrink-0" />
                            </div>
                          </TooltipTrigger>
                          <TooltipContent className="bg-destructive text-destructive-foreground">
                            <ul className="list-disc pl-4">
                                {cellIssues.map((issue, i) => <li key={i}>{issue.message}</li>)}
                            </ul>
                          </TooltipContent>
                        </Tooltip>
                      ) : (
                        cellContent
                      )}
                    </TableCell>
                  );
                })}
              </TableRow>
            ))}
          </TableBody>
        </Table>
      </div>
    </TooltipProvider>
  );
};
