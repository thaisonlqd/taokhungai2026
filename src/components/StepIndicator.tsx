import React from 'react';
import { Check, ChevronRight } from 'lucide-react';
import { motion } from "motion/react";

interface Step {
  id: number;
  title: string;
  description: string;
}

interface StepIndicatorProps {
  steps: Step[];
  currentStep: number;
}

const StepIndicator = ({ steps, currentStep }: StepIndicatorProps) => {
  return (
    <div className="w-full max-w-5xl mx-auto mb-16">
      <div className="flex items-center justify-between relative">
        {/* Background Line */}
        <div className="absolute top-5 left-0 w-full h-[1px] bg-slate-200 dark:bg-slate-800 z-0" />
        
        {/* Active Progress Line */}
        <div className="absolute top-5 left-0 h-[1px] bg-gradient-to-r from-indigo-600 to-violet-600 z-0 transition-all duration-1000 ease-in-out shadow-[0_0_10px_rgba(79,70,229,0.5)]" 
             style={{ width: `${((currentStep - 1) / (steps.length - 1)) * 100}%` }} />
        
        {steps.map((step, index) => {
          const isActive = currentStep === step.id;
          const isCompleted = currentStep > step.id;
          
          return (
            <div key={step.id} className="flex flex-col items-center relative z-10 group">
              {/* Step Circle */}
              <motion.div 
                initial={false}
                animate={{
                  backgroundColor: isCompleted ? "#10b981" : isActive ? "#4a75f9" : "transparent",
                  borderColor: isCompleted ? "#10b981" : isActive ? "#4a75f9" : "#e2e8f0",
                  scale: isActive ? 1.1 : 1,
                }}
                className={`w-10 h-10 rounded-xl flex items-center justify-center border-2 transition-all duration-500
                  ${isCompleted ? 'text-white' : isActive ? 'text-white shadow-xl shadow-indigo-500/20' : 'bg-white dark:bg-slate-900 text-slate-400 dark:border-slate-800'}`}
              >
                {isCompleted ? (
                  <Check className="w-5 h-5 stroke-[3]" />
                ) : (
                  <span className="text-xs font-black font-mono">0{step.id}</span>
                )}
              </motion.div>

              {/* Step Label */}
              <div className="mt-4 text-center">
                <p className={`text-[10px] font-black uppercase tracking-[0.2em] transition-colors duration-300 ${isActive ? 'text-indigo-600' : 'text-slate-400'}`}>
                  {step.title}
                </p>
                <p className={`text-[9px] font-bold uppercase tracking-tighter mt-1 opacity-0 group-hover:opacity-100 transition-opacity duration-300 hidden md:block ${isActive ? 'text-indigo-400' : 'text-slate-300'}`}>
                  {step.description}
                </p>
              </div>

              {/* Progress Line Overlay */}
              {index < steps.length - 1 && (
                <div className="absolute top-5 left-[calc(50%+20px)] w-[calc(100%-40px)] h-[2px] z-[-1] overflow-hidden hidden md:block">
                  <motion.div 
                    initial={{ x: "-100%" }}
                    animate={{ x: isCompleted ? "0%" : "-100%" }}
                    transition={{ duration: 0.8, ease: "easeInOut" }}
                    className="w-full h-full bg-indigo-600"
                  />
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
};

export default StepIndicator;
