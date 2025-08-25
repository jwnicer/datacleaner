"use client";

import type { FC } from 'react';
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Button } from "@/components/ui/button";
import { SlidersHorizontal } from "lucide-react";
import type { ColumnConfig, DataType } from '@/lib/data-doctor/types';
import { dataTypes } from '@/lib/data-doctor/types';

interface ColumnHeaderProps {
  column: ColumnConfig;
  onDataTypeChange: (columnId: string, dataType: DataType) => void;
  onEditRules: (column: ColumnConfig) => void;
}

export const ColumnHeader: FC<ColumnHeaderProps> = ({ column, onDataTypeChange, onEditRules }) => {
  return (
    <div className="flex flex-col gap-2 p-1">
      <span className="font-semibold text-foreground truncate">{column.name}</span>
      <div className="flex items-center gap-2">
        <Select
          value={column.dataType}
          onValueChange={(value) => onDataTypeChange(column.id, value as DataType)}
        >
          <SelectTrigger className="h-8 text-xs flex-1 min-w-0">
            <SelectValue placeholder="Data type" />
          </SelectTrigger>
          <SelectContent>
            {dataTypes.map((type) => (
              <SelectItem key={type} value={type} className="capitalize">
                {type}
              </SelectItem>
            ))}
          </SelectContent>
        </Select>
        <Button variant="ghost" size="icon" className="h-8 w-8" onClick={() => onEditRules(column)}>
          <SlidersHorizontal className="h-4 w-4" />
          <span className="sr-only">Edit Rules</span>
        </Button>
      </div>
    </div>
  );
};
