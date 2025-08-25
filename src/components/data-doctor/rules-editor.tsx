"use client";

import type { FC } from 'react';
import { useState } from 'react';
import {
  Sheet,
  SheetContent,
  SheetHeader,
  SheetTitle,
  SheetDescription,
  SheetFooter,
} from "@/components/ui/sheet";
import { Button } from "@/components/ui/button";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import type { ColumnConfig, Rule, RuleType } from "@/lib/data-doctor/types";
import { Trash2, PlusCircle } from "lucide-react";
import { nanoid } from 'nanoid';

interface RulesEditorProps {
  column: ColumnConfig;
  isOpen: boolean;
  onClose: () => void;
  onSave: (columnId: string, rules: Rule[]) => void;
}

const ruleDescriptions: Record<RuleType, string> = {
  required: "Value cannot be empty.",
  trim_whitespace: "Remove leading/trailing spaces.",
  normalize_whitespace: "Collapse multiple spaces into one.",
  lowercase: "Convert text to lowercase.",
  uppercase: "Convert text to uppercase.",
  title_case: "Convert text to Title Case.",
  valid_email: "Must be a valid email format.",
  valid_url: "Must be a valid URL format.",
  cast_to_numeric: "Attempt to convert to a number.",
  number_range: "Number must be within a range.",
  parse_date: "Attempt to parse as a date.",
  unique: "All values in this column must be unique.",
  match_regex: "Value must match a regular expression.",
};

const ruleTypesWithParams: RuleType[] = ['number_range', 'match_regex'];

export const RulesEditor: FC<RulesEditorProps> = ({ column, isOpen, onClose, onSave }) => {
  const [rules, setRules] = useState<Rule[]>(column.rules);
  const [newRuleType, setNewRuleType] = useState<RuleType | null>(null);

  const addRule = () => {
    if (newRuleType) {
      setRules([...rules, { type: newRuleType, id: nanoid() }]);
      setNewRuleType(null);
    }
  };

  const removeRule = (id: string) => {
    setRules(rules.filter(rule => rule.id !== id));
  };
  
  const updateRuleParam = (id: string, paramName: string, value: any) => {
    setRules(rules.map(rule => rule.id === id ? { ...rule, params: { ...rule.params, [paramName]: value } } : rule));
  };

  const handleSave = () => {
    onSave(column.id, rules);
  };
  
  const availableRules = Object.keys(ruleDescriptions).filter(r => !rules.some(rule => rule.type === r)) as RuleType[];

  return (
    <Sheet open={isOpen} onOpenChange={onClose}>
      <SheetContent className="sm:max-w-md flex flex-col">
        <SheetHeader>
          <SheetTitle>Edit Rules for "{column.name}"</SheetTitle>
          <SheetDescription>
            Define data quality rules. These will be used to find issues and clean the data.
          </SheetDescription>
        </SheetHeader>
        <div className="flex-1 overflow-y-auto p-1 -mx-4 px-4">
          <div className="space-y-4">
            {rules.map(rule => (
              <div key={rule.id} className="p-3 border rounded-lg bg-background">
                <div className="flex justify-between items-center">
                  <p className="font-semibold capitalize text-sm">{rule.type.replace(/_/g, ' ')}</p>
                  <Button variant="ghost" size="icon" className="h-7 w-7" onClick={() => removeRule(rule.id)}>
                    <Trash2 className="h-4 w-4 text-destructive" />
                  </Button>
                </div>
                <p className="text-xs text-muted-foreground">{ruleDescriptions[rule.type]}</p>
                {rule.type === 'number_range' && (
                  <div className="flex gap-2 mt-2">
                    <Input type="number" placeholder="Min" value={rule.params?.min || ''} onChange={e => updateRuleParam(rule.id, 'min', e.target.value)} />
                    <Input type="number" placeholder="Max" value={rule.params?.max || ''} onChange={e => updateRuleParam(rule.id, 'max', e.target.value)} />
                  </div>
                )}
                {rule.type === 'match_regex' && (
                   <div className="mt-2">
                    <Label htmlFor="regex-pattern" className="text-xs">Pattern</Label>
                    <Input id="regex-pattern" placeholder="/[a-z]+/" value={rule.params?.pattern || ''} onChange={e => updateRuleParam(rule.id, 'pattern', e.target.value)} className="font-code" />
                  </div>
                )}
              </div>
            ))}
          </div>
          <div className="mt-4 p-3 border border-dashed rounded-lg">
             <div className="flex gap-2">
               <Select onValueChange={(v) => setNewRuleType(v as RuleType)} value={newRuleType || ''}>
                <SelectTrigger>
                  <SelectValue placeholder="Select a rule to add" />
                </SelectTrigger>
                <SelectContent>
                  {availableRules.map(r => 
                    <SelectItem key={r} value={r} className="capitalize">{r.replace(/_/g, ' ')}</SelectItem>
                  )}
                </SelectContent>
              </Select>
              <Button onClick={addRule} disabled={!newRuleType} size="icon" variant="outline" className="shrink-0">
                <PlusCircle className="h-5 w-5" />
              </Button>
            </div>
          </div>
        </div>
        <SheetFooter>
          <Button variant="outline" onClick={onClose}>Cancel</Button>
          <Button onClick={handleSave}>Save Rules</Button>
        </SheetFooter>
      </SheetContent>
    </Sheet>
  );
};
