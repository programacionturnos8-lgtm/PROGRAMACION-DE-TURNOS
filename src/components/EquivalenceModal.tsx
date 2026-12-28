import React, { useState } from 'react';
import { X, Plus, Edit2, AlertCircle, Trash2 } from 'lucide-react';
import { useShifts } from '../context/ShiftContext';
import { ShiftEquivalence } from '../types/shifts';

interface EquivalenceModalProps {
  isOpen: boolean;
  onClose: () => void;
  readOnly?: boolean;
}

export const EquivalenceModal: React.FC<EquivalenceModalProps> = ({
  isOpen,
  onClose,
  readOnly = false
}) => {
  const { equivalences, updateEquivalence, deleteEquivalence, shifts } = useShifts();
  const [editingCode, setEditingCode] = useState<string | null>(null);
  const [formCodigo, setFormCodigo] = useState('');
  const [formDesc, setFormDesc] = useState('');
  const [formHorario, setFormHorario] = useState('');
  const [showAddForm, setShowAddForm] = useState(false);

  if (!isOpen) return null;

  // Encontrar códigos en los turnos actuales que no tienen equivalencia
  const existingCodesSet = new Set(equivalences.map(e => e.codigo.toUpperCase()));
  const missingCodesInShifts = Array.from(
    new Set(shifts.map(s => s.codigoTurno.toUpperCase()).filter(c => c && !existingCodesSet.has(c)))
  );

  const startEdit = (equiv: ShiftEquivalence) => {
    setEditingCode(equiv.codigo);
    setFormCodigo(equiv.codigo);
    setFormDesc(equiv.descripcion);
    setFormHorario(equiv.horario);
    setShowAddForm(true);
  };

  const handleSave = (e: React.FormEvent) => {
    e.preventDefault();
    if (!formCodigo.trim()) return;

    updateEquivalence({
      codigo: formCodigo.trim().toUpperCase(),
      descripcion: formDesc.trim() || `Turno ${formCodigo.trim().toUpperCase()}`,
      horario: formHorario.trim() || 'Horario según programación'
    });

    setEditingCode(null);
    setFormCodigo('');
    setFormDesc('');
    setFormHorario('');
    setShowAddForm(false);
  };

  const handleAddMissingCode = (code: string) => {
    setEditingCode(null);
    setFormCodigo(code);
    setFormDesc(`Turno Especial ${code}`);
    setFormHorario('08:00 a 17:00');
    setShowAddForm(true);
  };

  return (
    <div className="fixed inset-0 z-50 overflow-y-auto bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4">
      <div className="bg-white rounded-2xl max-w-2xl w-full max-h-[90vh] flex flex-col shadow-xl border border-slate-200 animate-in fade-in zoom-in-95 duration-150">
        {/* Cabecera del modal */}
        <div className="flex items-center justify-between p-5 border-b border-slate-200">
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              Tabla de Equivalencias de Turnos
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Definiciones reales de horarios y descripciones leídas del Excel
            </p>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100"
            aria-label="Cerrar modal"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Contenido con scroll */}
        <div className="p-5 overflow-y-auto space-y-4">
          {/* Advertencia si hay códigos sin definir (solo admin) */}
          {!readOnly && missingCodesInShifts.length > 0 && (
            <div className="p-3 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-900">
              <div className="flex items-center gap-1.5 font-bold mb-1">
                <AlertCircle className="w-4 h-4 text-amber-600" />
                <span>Códigos detectados en la programación sin equivalencia:</span>
              </div>
              <div className="flex flex-wrap gap-2 mt-2">
                {missingCodesInShifts.map((c) => (
                  <button
                    key={c}
                    type="button"
                    onClick={() => handleAddMissingCode(c)}
                    className="inline-flex items-center gap-1 bg-amber-100 hover:bg-amber-200 text-amber-900 font-mono-numbers px-2.5 py-1 rounded text-xs font-semibold"
                  >
                    <Plus className="w-3 h-3" />
                    <span>Definir {c}</span>
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Formulario para agregar / editar equivalencia */}
          {!readOnly && (showAddForm ? (
            <form onSubmit={handleSave} className="bg-slate-50 p-4 rounded-xl border border-slate-200 space-y-3">
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold text-slate-800 uppercase tracking-wide">
                  {editingCode ? `Editar Equivalencia (${editingCode})` : 'Registrar Nuevo Código'}
                </span>
                <button
                  type="button"
                  onClick={() => setShowAddForm(false)}
                  className="text-xs text-slate-500 hover:text-slate-700"
                >
                  Cancelar
                </button>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Código (ej: T1, T2)
                  </label>
                  <input
                    type="text"
                    required
                    value={formCodigo}
                    onChange={(e) => setFormCodigo(e.target.value)}
                    disabled={!!editingCode}
                    className="w-full text-xs font-mono-numbers font-bold uppercase p-2 border border-slate-300 rounded-lg bg-white"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Descripción del Turno
                  </label>
                  <input
                    type="text"
                    required
                    placeholder="Turno Mañana"
                    value={formDesc}
                    onChange={(e) => setFormDesc(e.target.value)}
                    className="w-full text-xs p-2 border border-slate-300 rounded-lg bg-white"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Horario (ej: 06:00 a 14:00)
                  </label>
                  <input
                    type="text"
                    required
                    placeholder="06:00 a 14:00"
                    value={formHorario}
                    onChange={(e) => setFormHorario(e.target.value)}
                    className="w-full text-xs font-mono-numbers p-2 border border-slate-300 rounded-lg bg-white"
                  />
                </div>
              </div>

              <div className="flex justify-end gap-2 pt-1">
                <button
                  type="submit"
                  className="px-4 py-2 bg-red-600 hover:bg-red-700 text-white font-semibold text-xs rounded-lg cursor-pointer"
                >
                  Guardar Equivalencia
                </button>
              </div>
            </form>
          ) : (
            <div className="flex justify-end">
              <button
                type="button"
                onClick={() => {
                  setEditingCode(null);
                  setFormCodigo('');
                  setFormDesc('');
                  setFormHorario('');
                  setShowAddForm(true);
                }}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-red-700 hover:text-red-800 bg-red-50 hover:bg-red-100 border border-red-200 px-3 py-1.5 rounded-lg cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Agregar Código Manualmente</span>
              </button>
            </div>
          ))}

          {/* Tabla de Códigos Existentes */}
          <div className="border border-neutral-200 rounded-xl overflow-hidden">
            <table className="w-full text-left text-xs border-collapse">
              <thead>
                <tr className="bg-neutral-100 text-neutral-700 uppercase font-bold border-b border-neutral-200">
                  <th className="py-2.5 px-3">Código</th>
                  <th className="py-2.5 px-3">Descripción</th>
                  <th className="py-2.5 px-3">Horario Real</th>
                  {!readOnly && <th className="py-2.5 px-3 text-right">Acción</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-neutral-100">
                {equivalences.map((eq) => (
                  <tr key={eq.codigo} className="hover:bg-red-50/30 transition-colors">
                    <td className="py-2.5 px-3 font-mono-numbers font-bold text-red-700">
                      {eq.codigo}
                    </td>
                    <td className="py-2.5 px-3 text-neutral-800 font-medium">
                      {eq.descripcion}
                    </td>
                    <td className="py-2.5 px-3 text-neutral-700 font-mono-numbers">
                      {eq.horario}
                    </td>
                    {!readOnly && (
                      <td className="py-2.5 px-3 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => startEdit(eq)}
                          className="p-1.5 text-neutral-500 hover:text-red-600 rounded cursor-pointer"
                          title="Editar equivalencia"
                        >
                          <Edit2 className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => deleteEquivalence(eq.codigo)}
                          className="p-1.5 text-neutral-400 hover:text-red-600 rounded cursor-pointer"
                          title="Eliminar equivalencia"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        {/* Pie del modal */}
        <div className="p-4 border-t border-neutral-200 bg-neutral-50 rounded-b-2xl flex items-center justify-between text-xs text-neutral-500">
          <span>Esta tabla se actualiza automáticamente al cargar el Excel de programación con su tabla lateral.</span>
          <button
            onClick={onClose}
            className="px-4 py-2 bg-neutral-200 hover:bg-neutral-300 font-semibold text-neutral-800 rounded-lg cursor-pointer"
          >
            Cerrar
          </button>
        </div>
      </div>
    </div>
  );
};
