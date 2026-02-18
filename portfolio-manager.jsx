import React, { useState } from 'react';
import { Plus, ChevronRight, ChevronDown, Trash2, Edit2, Save, X, GitBranch, Grid3x3, List, AlertCircle, Download, Upload, Sparkles } from 'lucide-react';
import * as XLSX from 'xlsx';

const PortfolioManager = () => {
  const [items, setItems] = useState([
    {
      id: '1',
      name: 'Digital Transformation Program',
      type: 'program',
      priority: 'high',
      evolutionStatus: 'evolve',
      isRTB: false,
      needsRoadmap: true,
      owner: 'Jane Smith',
      parentId: null,
      dependencies: [],
      description: 'Modernize core systems and processes'
    },
    {
      id: '2',
      name: 'Customer Portal Redesign',
      type: 'project',
      priority: 'high',
      evolutionStatus: 'evolve',
      isRTB: false,
      needsRoadmap: false,
      owner: 'John Doe',
      parentId: '1',
      dependencies: [],
      description: 'New customer-facing portal'
    },
    {
      id: '3',
      name: 'Infrastructure Maintenance',
      type: 'program',
      priority: 'medium',
      evolutionStatus: 'sustain',
      isRTB: true,
      needsRoadmap: false,
      owner: 'Mike Johnson',
      parentId: null,
      dependencies: [],
      description: 'Ongoing infrastructure operations'
    }
  ]);

  const [currentView, setCurrentView] = useState('tree');
  const [expandedItems, setExpandedItems] = useState(new Set(['1', '3']));
  const [editingItem, setEditingItem] = useState(null);
  const [showAddForm, setShowAddForm] = useState(false);
  const [draggedItem, setDraggedItem] = useState(null);
  const [dragOverItem, setDragOverItem] = useState(null);
  const [newItem, setNewItem] = useState({
    name: '',
    type: 'project',
    priority: 'medium',
    evolutionStatus: 'evolve',
    isRTB: false,
    needsRoadmap: false,
    owner: '',
    parentId: null,
    dependencies: [],
    description: ''
  });

  const toggleExpand = (id) => {
    const newExpanded = new Set(expandedItems);
    if (newExpanded.has(id)) {
      newExpanded.delete(id);
    } else {
      newExpanded.add(id);
    }
    setExpandedItems(newExpanded);
  };

  const addItem = () => {
    const id = Date.now().toString();
    setItems([...items, { ...newItem, id }]);
    setNewItem({
      name: '',
      type: 'project',
      priority: 'medium',
      evolutionStatus: 'evolve',
      isRTB: false,
      needsRoadmap: false,
      owner: '',
      parentId: null,
      dependencies: [],
      description: ''
    });
    setShowAddForm(false);
  };

  const deleteItem = (id) => {
    // Check if any items depend on this one
    const hasDependents = items.some(item => item.dependencies.includes(id));
    if (hasDependents) {
      alert('Cannot delete: other items depend on this one');
      return;
    }
    // Also delete children
    const toDelete = new Set([id]);
    const findChildren = (parentId) => {
      items.forEach(item => {
        if (item.parentId === parentId) {
          toDelete.add(item.id);
          findChildren(item.id);
        }
      });
    };
    findChildren(id);
    setItems(items.filter(item => !toDelete.has(item.id)));
  };

  const updateItem = (id, updates) => {
    setItems(items.map(item => item.id === id ? { ...item, ...updates } : item));
  };

  const saveEdit = () => {
    if (editingItem) {
      updateItem(editingItem.id, editingItem);
      setEditingItem(null);
    }
  };

  const handleExcelImport = (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet);

        const importedItems = jsonData.map((row, index) => ({
          id: Date.now().toString() + index,
          name: row['Name'] || row['Project Name'] || row['Program Name'] || `Item ${index + 1}`,
          type: (row['Type'] || row['Program or Project'] || 'project').toLowerCase().includes('program') ? 'program' : 'project',
          priority: (row['Priority'] || row['Priority in FY27'] || 'medium').toLowerCase(),
          evolutionStatus: (row['Evolution Status'] || row['Evolve or Sustain'] || 'evolve').toLowerCase(),
          isRTB: row['RTB'] === 'Yes' || row['Run the Business'] === 'Yes' || row['Is this run the business work'] === 'Yes' || false,
          needsRoadmap: row['Roadmap'] === 'Yes' || row['Multi-year Roadmap Needed'] === 'Yes' || row['Multi-year roadmap needed'] === 'Yes' || false,
          owner: row['Owner'] || '',
          parentId: null,
          dependencies: [],
          description: row['Description'] || row['Notes'] || ''
        }));

        setItems(importedItems);
        alert(`Successfully imported ${importedItems.length} items from Excel!`);
      } catch (error) {
        alert('Error importing Excel file. Please check the format and try again.');
        console.error(error);
      }
    };
    reader.readAsArrayBuffer(file);
    event.target.value = '';
  };

  const exportToExcel = () => {
    const exportData = items.map(item => {
      const dependsOnNames = items
        .filter(i => item.dependencies.includes(i.id))
        .map(i => i.name)
        .join(', ');
      
      const parentName = item.parentId 
        ? items.find(i => i.id === item.parentId)?.name || ''
        : '';

      return {
        'Name': item.name,
        'Type': item.type.charAt(0).toUpperCase() + item.type.slice(1),
        'Priority in FY27': item.priority.charAt(0).toUpperCase() + item.priority.slice(1),
        'Evolve or Sustain': item.evolutionStatus.charAt(0).toUpperCase() + item.evolutionStatus.slice(1),
        'Is this run the business work': item.isRTB ? 'Yes' : 'No',
        'Multi-year roadmap needed': item.needsRoadmap ? 'Yes' : 'No',
        'Owner': item.owner,
        'Parent Program': parentName,
        'Depends On': dependsOnNames,
        'Description': item.description
      };
    });

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    
    // Set column widths
    const colWidths = [
      { wch: 30 }, // Name
      { wch: 10 }, // Type
      { wch: 15 }, // Priority
      { wch: 15 }, // Evolve/Sustain
      { wch: 12 }, // RTB
      { wch: 12 }, // Roadmap
      { wch: 20 }, // Owner
      { wch: 25 }, // Parent
      { wch: 30 }, // Dependencies
      { wch: 40 }  // Description
    ];
    worksheet['!cols'] = colWidths;

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Portfolio');
    
    const fileName = `Portfolio_FY27_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(workbook, fileName);
  };

  const handleDragStart = (e, item) => {
    setDraggedItem(item);
    e.dataTransfer.effectAllowed = 'move';
  };

  const handleDragOver = (e, item) => {
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';
    setDragOverItem(item);
  };

  const handleDragLeave = () => {
    setDragOverItem(null);
  };

  const handleDrop = (e, targetItem) => {
    e.preventDefault();
    e.stopPropagation();
    
    if (!draggedItem || draggedItem.id === targetItem?.id) {
      setDraggedItem(null);
      setDragOverItem(null);
      return;
    }

    // Check if trying to nest a program under a project
    if (draggedItem.type === 'program' && targetItem && targetItem.type === 'project') {
      alert('Cannot nest a program under a project. Programs can only be top-level or contain projects.');
      setDraggedItem(null);
      setDragOverItem(null);
      return;
    }

    // Check if trying to create circular dependency (drag item under its own child)
    const isDescendant = (parentId, childId) => {
      const children = items.filter(i => i.parentId === parentId);
      if (children.some(c => c.id === childId)) return true;
      return children.some(c => isDescendant(c.id, childId));
    };

    if (targetItem && isDescendant(draggedItem.id, targetItem.id)) {
      alert('Cannot nest an item under its own descendant.');
      setDraggedItem(null);
      setDragOverItem(null);
      return;
    }

    // Update parent
    const newParentId = targetItem?.type === 'program' ? targetItem.id : null;
    updateItem(draggedItem.id, { parentId: newParentId });
    
    // Auto-expand the target program if dropping into it
    if (newParentId) {
      setExpandedItems(new Set([...expandedItems, newParentId]));
    }

    setDraggedItem(null);
    setDragOverItem(null);
  };

  const handleDropToTopLevel = (e) => {
    e.preventDefault();
    if (draggedItem) {
      updateItem(draggedItem.id, { parentId: null });
      setDraggedItem(null);
      setDragOverItem(null);
    }
  };

  const getChildren = (parentId) => {
    return items.filter(item => item.parentId === parentId);
  };

  const getPriorityColor = (priority) => {
    switch (priority) {
      case 'high': return 'bg-gradient-to-r from-rose-100 to-pink-100 text-rose-700 border-rose-300';
      case 'medium': return 'bg-gradient-to-r from-amber-100 to-yellow-100 text-amber-700 border-amber-300';
      case 'low': return 'bg-gradient-to-r from-emerald-100 to-teal-100 text-emerald-700 border-emerald-300';
      default: return 'bg-gradient-to-r from-gray-100 to-slate-100 text-gray-700 border-gray-300';
    }
  };

  const TreeItem = ({ item, level = 0 }) => {
    const children = getChildren(item.id);
    const hasChildren = children.length > 0;
    const isExpanded = expandedItems.has(item.id);
    const isEditing = editingItem?.id === item.id;
    const isDragging = draggedItem?.id === item.id;
    const isDragOver = dragOverItem?.id === item.id;

    return (
      <div className="mb-2">
        <div 
          draggable={!isEditing}
          onDragStart={(e) => handleDragStart(e, item)}
          onDragOver={(e) => handleDragOver(e, item)}
          onDragLeave={handleDragLeave}
          onDrop={(e) => handleDrop(e, item)}
          className={`group flex items-center gap-3 p-4 rounded-xl border-2 transition-all duration-200 ${
            item.type === 'program' 
              ? 'bg-gradient-to-br from-indigo-50 via-purple-50 to-pink-50 border-indigo-200 shadow-sm' 
              : 'bg-white border-slate-200 hover:border-indigo-300 shadow-sm'
          } ${isDragging ? 'opacity-40 scale-95' : ''} ${
            isDragOver && item.type === 'program' ? 'border-emerald-400 border-4 bg-emerald-50 scale-102' : ''
          } hover:shadow-lg cursor-move transform hover:scale-101`}
          style={{ marginLeft: `${level * 32}px` }}
        >
          {hasChildren && (
            <button 
              onClick={() => toggleExpand(item.id)} 
              className="text-indigo-600 hover:text-indigo-800 hover:bg-indigo-100 rounded-lg p-1 transition-all"
            >
              {isExpanded ? <ChevronDown size={20} /> : <ChevronRight size={20} />}
            </button>
          )}
          {!hasChildren && <div className="w-5" />}
          
          <div className="flex-1 min-w-0">
            {isEditing ? (
              <input
                value={editingItem.name}
                onChange={(e) => setEditingItem({ ...editingItem, name: e.target.value })}
                className="px-3 py-2 border-2 border-indigo-300 rounded-lg w-full font-semibold focus:outline-none focus:ring-2 focus:ring-indigo-500"
                style={{ fontFamily: 'system-ui, -apple-system, sans-serif' }}
              />
            ) : (
              <div>
                <div className="flex items-center gap-2 mb-1">
                  <span 
                    className={`font-bold text-lg ${item.type === 'program' ? 'text-indigo-900' : 'text-slate-800'}`}
                    style={{ fontFamily: 'system-ui, -apple-system, sans-serif' }}
                  >
                    {item.name}
                  </span>
                  <span className={`text-xs px-2.5 py-1 rounded-full font-semibold ${
                    item.type === 'program' 
                      ? 'bg-indigo-600 text-white' 
                      : 'bg-slate-200 text-slate-700'
                  }`}>
                    {item.type}
                  </span>
                </div>
                {item.description && (
                  <div className="text-sm text-slate-600 leading-relaxed">{item.description}</div>
                )}
              </div>
            )}
          </div>

          <div className="flex items-center gap-2 flex-shrink-0">
            <span className={`text-xs px-3 py-1.5 rounded-full border-2 font-bold shadow-sm ${getPriorityColor(item.priority)}`}>
              {item.priority.toUpperCase()}
            </span>
            <span className="text-xs px-3 py-1.5 rounded-full bg-gradient-to-r from-violet-100 to-purple-100 text-violet-700 border-2 border-violet-300 font-semibold shadow-sm">
              {item.evolutionStatus}
            </span>
            {item.isRTB && (
              <span className="text-xs px-3 py-1.5 rounded-full bg-gradient-to-r from-orange-100 to-amber-100 text-orange-700 border-2 border-orange-300 font-semibold shadow-sm">
                RTB
              </span>
            )}
            {item.needsRoadmap && (
              <span className="text-xs px-3 py-1.5 rounded-full bg-gradient-to-r from-cyan-100 to-blue-100 text-cyan-700 border-2 border-cyan-300 font-semibold shadow-sm">
                Roadmap
              </span>
            )}
            <span className="text-sm text-slate-600 font-medium px-2">{item.owner}</span>
            
            {isEditing ? (
              <>
                <button 
                  onClick={saveEdit} 
                  className="text-emerald-600 hover:text-emerald-800 hover:bg-emerald-100 p-2 rounded-lg transition-all"
                >
                  <Save size={18} />
                </button>
                <button 
                  onClick={() => setEditingItem(null)} 
                  className="text-slate-600 hover:text-slate-800 hover:bg-slate-100 p-2 rounded-lg transition-all"
                >
                  <X size={18} />
                </button>
              </>
            ) : (
              <>
                <button 
                  onClick={() => setEditingItem(item)} 
                  className="text-indigo-600 hover:text-indigo-800 hover:bg-indigo-100 p-2 rounded-lg transition-all opacity-0 group-hover:opacity-100"
                >
                  <Edit2 size={18} />
                </button>
                <button 
                  onClick={() => deleteItem(item.id)} 
                  className="text-rose-600 hover:text-rose-800 hover:bg-rose-100 p-2 rounded-lg transition-all opacity-0 group-hover:opacity-100"
                >
                  <Trash2 size={18} />
                </button>
              </>
            )}
          </div>
        </div>

        {hasChildren && isExpanded && (
          <div className="mt-2">
            {children.map(child => (
              <TreeItem key={child.id} item={child} level={level + 1} />
            ))}
          </div>
        )}
      </div>
    );
  };

  const PriorityMatrixView = () => {
    const matrix = {
      'high-evolve': [],
      'high-sustain': [],
      'medium-evolve': [],
      'medium-sustain': [],
      'low-evolve': [],
      'low-sustain': []
    };

    items.forEach(item => {
      const key = `${item.priority}-${item.evolutionStatus}`;
      if (matrix[key]) {
        matrix[key].push(item);
      }
    });

    const MatrixCell = ({ priority, evolution, items }) => (
      <div className={`border-2 rounded-2xl p-5 min-h-36 shadow-lg transition-all hover:shadow-xl hover:scale-101 ${getPriorityColor(priority)}`}>
        <h4 className="font-bold mb-3 text-base capitalize flex items-center gap-2">
          <span className="text-2xl">{priority === 'high' ? '🔥' : priority === 'medium' ? '⚡' : '🌱'}</span>
          {priority} Priority · {evolution}
        </h4>
        {items.length === 0 ? (
          <p className="text-sm opacity-60 italic">No items yet</p>
        ) : (
          <div className="space-y-2">
            {items.map(item => (
              <div key={item.id} className="bg-white bg-opacity-90 backdrop-blur p-3 rounded-lg text-sm shadow-sm hover:shadow-md transition-all border border-slate-200">
                <div className="font-bold text-slate-800">{item.name}</div>
                <div className="text-xs text-slate-600 mt-1 flex items-center gap-2">
                  <span>{item.owner}</span>
                  {item.isRTB && <span className="bg-orange-200 text-orange-800 px-2 py-0.5 rounded-full font-semibold">RTB</span>}
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    );

    return (
      <div className="space-y-5">
        <div className="grid grid-cols-2 gap-5">
          <MatrixCell priority="high" evolution="evolve" items={matrix['high-evolve']} />
          <MatrixCell priority="high" evolution="sustain" items={matrix['high-sustain']} />
        </div>
        <div className="grid grid-cols-2 gap-5">
          <MatrixCell priority="medium" evolution="evolve" items={matrix['medium-evolve']} />
          <MatrixCell priority="medium" evolution="sustain" items={matrix['medium-sustain']} />
        </div>
        <div className="grid grid-cols-2 gap-5">
          <MatrixCell priority="low" evolution="evolve" items={matrix['low-evolve']} />
          <MatrixCell priority="low" evolution="sustain" items={matrix['low-sustain']} />
        </div>
      </div>
    );
  };

  const DependencyMapView = () => {
    return (
      <div className="space-y-5">
        <div className="bg-gradient-to-br from-blue-50 to-indigo-50 border-2 border-indigo-300 rounded-2xl p-5 shadow-lg">
          <div className="flex items-center gap-3 mb-3">
            <AlertCircle className="text-indigo-600" size={24} />
            <h3 className="font-black text-xl text-indigo-900">Dependency Management</h3>
          </div>
          <p className="text-sm text-indigo-800 leading-relaxed font-medium">
            Click on any item below to add dependencies. Dependencies help you understand which projects must be completed before others can start.
          </p>
        </div>

        {items.map(item => {
          const dependsOn = items.filter(i => item.dependencies.includes(i.id));
          const dependents = items.filter(i => i.dependencies.includes(item.id));
          
          return (
            <div key={item.id} className="border-2 border-slate-200 rounded-2xl p-6 bg-white shadow-lg hover:shadow-xl transition-all">
              <div className="flex items-center justify-between mb-4">
                <div>
                  <h4 className="font-black text-xl text-slate-800 mb-2">{item.name}</h4>
                  <div className="flex gap-2">
                    <span className={`text-xs px-3 py-1 rounded-full font-semibold ${
                      item.type === 'program' ? 'bg-indigo-600 text-white' : 'bg-slate-200 text-slate-700'
                    }`}>
                      {item.type}
                    </span>
                    <span className={`text-xs px-3 py-1.5 rounded-full border-2 font-bold shadow-sm ${getPriorityColor(item.priority)}`}>
                      {item.priority.toUpperCase()}
                    </span>
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-2 gap-5">
                <div>
                  <h5 className="font-bold text-base mb-3 text-slate-700 flex items-center gap-2">
                    <span className="text-xl">⬅️</span> Depends On:
                  </h5>
                  {dependsOn.length === 0 ? (
                    <p className="text-sm text-slate-500 italic">No dependencies</p>
                  ) : (
                    <div className="space-y-2">
                      {dependsOn.map(dep => (
                        <div key={dep.id} className="text-sm bg-gradient-to-r from-blue-50 to-indigo-50 p-3 rounded-xl flex items-center gap-2 border-2 border-blue-200 shadow-sm">
                          <GitBranch size={16} className="text-blue-600 flex-shrink-0" />
                          <span className="font-semibold text-blue-800 flex-1">{dep.name}</span>
                          <button
                            onClick={() => {
                              updateItem(item.id, {
                                dependencies: item.dependencies.filter(d => d !== dep.id)
                              });
                            }}
                            className="text-rose-600 hover:text-rose-800 hover:bg-rose-100 p-1 rounded-lg transition-all"
                          >
                            <X size={16} />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                  <select
                    onChange={(e) => {
                      if (e.target.value) {
                        updateItem(item.id, {
                          dependencies: [...item.dependencies, e.target.value]
                        });
                        e.target.value = '';
                      }
                    }}
                    className="mt-3 text-sm border-2 border-slate-300 rounded-xl px-3 py-2 w-full font-semibold focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  >
                    <option value="">+ Add dependency</option>
                    {items
                      .filter(i => i.id !== item.id && !item.dependencies.includes(i.id))
                      .map(i => (
                        <option key={i.id} value={i.id}>{i.name}</option>
                      ))}
                  </select>
                </div>

                <div>
                  <h5 className="font-bold text-base mb-3 text-slate-700 flex items-center gap-2">
                    <span className="text-xl">➡️</span> Blocks:
                  </h5>
                  {dependents.length === 0 ? (
                    <p className="text-sm text-slate-500 italic">Nothing blocked</p>
                  ) : (
                    <div className="space-y-2">
                      {dependents.map(dep => (
                        <div key={dep.id} className="text-sm bg-gradient-to-r from-orange-50 to-amber-50 p-3 rounded-xl flex items-center gap-2 border-2 border-orange-200 shadow-sm">
                          <GitBranch size={16} className="text-orange-600 flex-shrink-0" />
                          <span className="font-semibold text-orange-800">{dep.name}</span>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            </div>
          );
        })}
      </div>
    );
  };

  const AddItemForm = () => (
    <div className="border-2 border-indigo-300 rounded-2xl p-6 bg-gradient-to-br from-indigo-50 to-purple-50 mb-6 shadow-lg">
      <h3 className="font-black text-2xl mb-5 text-indigo-900">✨ Add New Item</h3>
      <div className="grid grid-cols-2 gap-4 mb-4">
        <div>
          <label className="block text-sm font-bold mb-2 text-slate-700">Name *</label>
          <input
            value={newItem.name}
            onChange={(e) => setNewItem({ ...newItem, name: e.target.value })}
            className="w-full px-4 py-3 border-2 border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent font-medium"
            placeholder="Project or program name"
          />
        </div>
        <div>
          <label className="block text-sm font-bold mb-2 text-slate-700">Type *</label>
          <select
            value={newItem.type}
            onChange={(e) => setNewItem({ ...newItem, type: e.target.value })}
            className="w-full px-4 py-3 border-2 border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent font-medium"
          >
            <option value="project">Project</option>
            <option value="program">Program</option>
          </select>
        </div>
        <div>
          <label className="block text-sm font-bold mb-2 text-slate-700">Priority</label>
          <select
            value={newItem.priority}
            onChange={(e) => setNewItem({ ...newItem, priority: e.target.value })}
            className="w-full px-4 py-3 border-2 border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent font-medium"
          >
            <option value="high">High</option>
            <option value="medium">Medium</option>
            <option value="low">Low</option>
          </select>
        </div>
        <div>
          <label className="block text-sm font-bold mb-2 text-slate-700">Evolution Status</label>
          <select
            value={newItem.evolutionStatus}
            onChange={(e) => setNewItem({ ...newItem, evolutionStatus: e.target.value })}
            className="w-full px-4 py-3 border-2 border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent font-medium"
          >
            <option value="evolve">Evolve</option>
            <option value="sustain">Sustain</option>
          </select>
        </div>
        <div>
          <label className="block text-sm font-bold mb-2 text-slate-700">Owner</label>
          <input
            value={newItem.owner}
            onChange={(e) => setNewItem({ ...newItem, owner: e.target.value })}
            className="w-full px-4 py-3 border-2 border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent font-medium"
            placeholder="Owner name"
          />
        </div>
        <div>
          <label className="block text-sm font-bold mb-2 text-slate-700">Parent Program</label>
          <select
            value={newItem.parentId || ''}
            onChange={(e) => setNewItem({ ...newItem, parentId: e.target.value || null })}
            className="w-full px-4 py-3 border-2 border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent font-medium"
          >
            <option value="">None (Top Level)</option>
            {items.filter(i => i.type === 'program').map(i => (
              <option key={i.id} value={i.id}>{i.name}</option>
            ))}
          </select>
        </div>
      </div>
      <div className="mb-4">
        <label className="block text-sm font-bold mb-2 text-slate-700">Description</label>
        <textarea
          value={newItem.description}
          onChange={(e) => setNewItem({ ...newItem, description: e.target.value })}
          className="w-full px-4 py-3 border-2 border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent font-medium"
          rows="3"
          placeholder="Brief description"
        />
      </div>
      <div className="flex gap-6 mb-5">
        <label className="flex items-center gap-2 cursor-pointer">
          <input
            type="checkbox"
            checked={newItem.isRTB}
            onChange={(e) => setNewItem({ ...newItem, isRTB: e.target.checked })}
            className="w-5 h-5 text-indigo-600 rounded focus:ring-2 focus:ring-indigo-500"
          />
          <span className="text-sm font-semibold text-slate-700">Run the Business (RTB)</span>
        </label>
        <label className="flex items-center gap-2 cursor-pointer">
          <input
            type="checkbox"
            checked={newItem.needsRoadmap}
            onChange={(e) => setNewItem({ ...newItem, needsRoadmap: e.target.checked })}
            className="w-5 h-5 text-indigo-600 rounded focus:ring-2 focus:ring-indigo-500"
          />
          <span className="text-sm font-semibold text-slate-700">Multi-year Roadmap Needed</span>
        </label>
      </div>
      <div className="flex gap-3">
        <button
          onClick={addItem}
          disabled={!newItem.name}
          className="px-6 py-3 bg-gradient-to-r from-indigo-600 to-purple-600 text-white rounded-xl hover:from-indigo-700 hover:to-purple-700 disabled:from-slate-300 disabled:to-slate-400 disabled:cursor-not-allowed font-bold shadow-md hover:shadow-lg transition-all transform hover:scale-105"
        >
          Add Item
        </button>
        <button
          onClick={() => setShowAddForm(false)}
          className="px-6 py-3 bg-white border-2 border-slate-300 text-slate-700 rounded-xl hover:bg-slate-50 font-bold shadow-md hover:shadow-lg transition-all transform hover:scale-105"
        >
          Cancel
        </button>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 via-indigo-50 to-purple-50">
      <div className="max-w-7xl mx-auto p-8">
        <div className="mb-8 text-center">
          <div className="inline-flex items-center gap-3 mb-3">
            <Sparkles className="text-indigo-600" size={32} />
            <h1 className="text-5xl font-black bg-gradient-to-r from-indigo-600 via-purple-600 to-pink-600 bg-clip-text text-transparent" style={{ fontFamily: 'system-ui, -apple-system, sans-serif' }}>
              Portfolio Manager
            </h1>
            <Sparkles className="text-purple-600" size={32} />
          </div>
          <p className="text-slate-600 text-lg font-medium">FY27 Planning · Organize, Prioritize, and Scope Your Work</p>
        </div>

      <div className="flex gap-3 mb-6 flex-wrap justify-center">
        <button
          onClick={() => setCurrentView('tree')}
          className={`flex items-center gap-2 px-6 py-3 rounded-xl font-bold transition-all shadow-md hover:shadow-lg transform hover:scale-105 ${
            currentView === 'tree' 
              ? 'bg-gradient-to-r from-indigo-600 to-purple-600 text-white' 
              : 'bg-white text-slate-700 hover:bg-slate-50'
          }`}
        >
          <List size={20} />
          Tree View
        </button>
        <button
          onClick={() => setCurrentView('matrix')}
          className={`flex items-center gap-2 px-6 py-3 rounded-xl font-bold transition-all shadow-md hover:shadow-lg transform hover:scale-105 ${
            currentView === 'matrix' 
              ? 'bg-gradient-to-r from-indigo-600 to-purple-600 text-white' 
              : 'bg-white text-slate-700 hover:bg-slate-50'
          }`}
        >
          <Grid3x3 size={20} />
          Priority Matrix
        </button>
        <button
          onClick={() => setCurrentView('dependencies')}
          className={`flex items-center gap-2 px-6 py-3 rounded-xl font-bold transition-all shadow-md hover:shadow-lg transform hover:scale-105 ${
            currentView === 'dependencies' 
              ? 'bg-gradient-to-r from-indigo-600 to-purple-600 text-white' 
              : 'bg-white text-slate-700 hover:bg-slate-50'
          }`}
        >
          <GitBranch size={20} />
          Dependencies
        </button>
        
        <div className="flex gap-3">
          <label className="flex items-center gap-2 px-6 py-3 bg-gradient-to-r from-violet-600 to-purple-600 text-white rounded-xl hover:from-violet-700 hover:to-purple-700 cursor-pointer font-bold shadow-md hover:shadow-lg transform hover:scale-105 transition-all">
            <Upload size={20} />
            Import Excel
            <input
              type="file"
              accept=".xlsx,.xls"
              onChange={handleExcelImport}
              className="hidden"
            />
          </label>
          <button
            onClick={exportToExcel}
            className="flex items-center gap-2 px-6 py-3 bg-gradient-to-r from-cyan-600 to-blue-600 text-white rounded-xl hover:from-cyan-700 hover:to-blue-700 font-bold shadow-md hover:shadow-lg transform hover:scale-105 transition-all"
          >
            <Download size={20} />
            Export Excel
          </button>
          <button
            onClick={() => setShowAddForm(!showAddForm)}
            className="flex items-center gap-2 px-6 py-3 bg-gradient-to-r from-emerald-600 to-teal-600 text-white rounded-xl hover:from-emerald-700 hover:to-teal-700 font-bold shadow-md hover:shadow-lg transform hover:scale-105 transition-all"
          >
            <Plus size={20} />
            Add Item
          </button>
        </div>
      </div>

      {showAddForm && <AddItemForm />}

      <div className="bg-white/80 backdrop-blur rounded-2xl shadow-2xl p-8 border-2 border-slate-200">
        {currentView === 'tree' && (
          <div>
            <div className="flex items-center justify-between mb-6">
              <h2 className="text-3xl font-black text-slate-800">Hierarchical View</h2>
              <div className="text-sm bg-gradient-to-r from-amber-100 to-yellow-100 border-2 border-amber-300 px-4 py-2 rounded-xl font-semibold text-amber-800">
                💡 <strong>Drag & Drop:</strong> Drag items onto programs to nest them
              </div>
            </div>
            
            <div
              onDragOver={(e) => { e.preventDefault(); e.dataTransfer.dropEffect = 'move'; }}
              onDrop={handleDropToTopLevel}
              className={`min-h-12 mb-5 p-4 border-2 border-dashed rounded-xl transition-all ${
                draggedItem ? 'border-indigo-400 bg-gradient-to-r from-indigo-50 to-purple-50 shadow-lg' : 'border-slate-300 bg-slate-50'
              }`}
            >
              {draggedItem ? (
                <div className="text-center text-base text-indigo-700 font-bold">
                  ⬆️ Drop here to move "<span className="text-purple-700">{draggedItem.name}</span>" to top-level
                </div>
              ) : (
                <div className="text-center text-sm text-slate-400 font-medium">
                  Drop zone for top-level items
                </div>
              )}
            </div>

            <div className="space-y-2">
              {items.filter(item => !item.parentId).map(item => (
                <TreeItem key={item.id} item={item} />
              ))}
            </div>
          </div>
        )}

        {currentView === 'matrix' && (
          <div>
            <h2 className="text-3xl font-black mb-6 text-slate-800">Priority Matrix: Evolution × Priority</h2>
            <PriorityMatrixView />
          </div>
        )}

        {currentView === 'dependencies' && (
          <div>
            <h2 className="text-3xl font-black mb-6 text-slate-800">Dependency Map</h2>
            <DependencyMapView />
          </div>
        )}
      </div>

      <div className="mt-6 p-6 bg-gradient-to-br from-slate-100 to-slate-200 rounded-2xl shadow-lg border-2 border-slate-300">
        <h3 className="font-black text-xl mb-4 text-slate-800">📊 Summary Stats</h3>
        <div className="grid grid-cols-4 gap-4">
          <div className="bg-white p-4 rounded-xl shadow-sm border-2 border-slate-200">
            <div className="text-3xl font-black text-indigo-600 mb-1">{items.length}</div>
            <div className="text-sm font-semibold text-slate-600">Total Items</div>
          </div>
          <div className="bg-white p-4 rounded-xl shadow-sm border-2 border-slate-200">
            <div className="text-3xl font-black text-purple-600 mb-1">{items.filter(i => i.type === 'program').length}</div>
            <div className="text-sm font-semibold text-slate-600">Programs</div>
          </div>
          <div className="bg-white p-4 rounded-xl shadow-sm border-2 border-slate-200">
            <div className="text-3xl font-black text-pink-600 mb-1">{items.filter(i => i.type === 'project').length}</div>
            <div className="text-sm font-semibold text-slate-600">Projects</div>
          </div>
          <div className="bg-white p-4 rounded-xl shadow-sm border-2 border-slate-200">
            <div className="text-3xl font-black text-rose-600 mb-1">{items.filter(i => i.priority === 'high').length}</div>
            <div className="text-sm font-semibold text-slate-600">High Priority</div>
          </div>
        </div>
      </div>

      <div className="mt-6 p-6 bg-gradient-to-br from-blue-50 to-indigo-50 border-2 border-indigo-200 rounded-2xl shadow-lg">
        <h3 className="font-black text-xl mb-3 text-indigo-900 flex items-center gap-2">
          💡 Excel Integration
        </h3>
        <div className="text-sm text-indigo-800 space-y-2 leading-relaxed">
          <p><strong className="text-indigo-900">Import:</strong> Upload your existing Excel file with columns like "Name", "Type", "Priority in FY27", "Owner", etc. The tool will automatically map your columns.</p>
          <p><strong className="text-indigo-900">Export:</strong> Download your current portfolio as an Excel file to share with stakeholders or archive your planning work.</p>
          <p><strong className="text-indigo-900">Supported columns:</strong> Name, Type (Program/Project), Priority, Evolve or Sustain, RTB, Multi-year Roadmap, Owner, Parent Program, Dependencies, Description</p>
        </div>
      </div>
    </div>
    </div>
  );
};

export default PortfolioManager;
