// Distribution Receipt Builder Logic
document.addEventListener('DOMContentLoaded', function () {
  const searchInput = document.getElementById('medicineSearchInput');
  const searchResults = document.getElementById('searchResults');
  const dropdownSelect = document.getElementById('medicineDropdownSelect');
  const selectedMedName = document.getElementById('selectedMedName');
  const selectedMedBatchExp = document.getElementById('selectedMedBatchExp');
  const selectedMedStock = document.getElementById('selectedMedStock');
  const medQtyInput = document.getElementById('medQtyInput');
  const addMedBtn = document.getElementById('addMedBtn');
  const itemsTableBody = document.getElementById('receiptItemsBody');
  const emptyRow = document.getElementById('emptyReceiptRow');
  const itemsJsonInput = document.getElementById('items_json');
  const generateBtn = document.getElementById('generateReceiptBtn');
  const stagedCountBadge = document.getElementById('stagedCountBadge');

  // Warning Modal elements
  const modalEl = document.getElementById('stockWarningModal');
  const warningMedName = document.getElementById('warningMedName');
  const warningAvailableStock = document.getElementById('warningAvailableStock');
  const warningRequestedQty = document.getElementById('warningRequestedQty');
  let stockModalInstance = null;

  if (modalEl) {
    stockModalInstance = new bootstrap.Modal(modalEl);
  }

  function showStockWarning(medName, availableStock, requestedQty) {
    if (warningMedName) warningMedName.textContent = medName;
    if (warningAvailableStock) warningAvailableStock.textContent = `${availableStock} units`;
    if (warningRequestedQty) warningRequestedQty.textContent = `${requestedQty} units`;
    
    if (stockModalInstance) {
      stockModalInstance.show();
    } else {
      alert(`⚠️ Insufficient Stock Warning!
Medicine: ${medName}
Available: ${availableStock} units
Requested: ${requestedQty} units`);
    }
  }

  let currentSelectedMed = null;
  let receiptItems = [];

  // Dropdown Select listener
  if (dropdownSelect) {
    dropdownSelect.addEventListener('change', function () {
      const selectedOpt = dropdownSelect.options[dropdownSelect.selectedIndex];
      if (!selectedOpt || !selectedOpt.value) {
        currentSelectedMed = null;
        selectedMedName.textContent = 'Select medicine above';
        if (selectedMedBatchExp) selectedMedBatchExp.textContent = '';
        selectedMedStock.textContent = '';
        return;
      }

      const med = {
        id: parseInt(selectedOpt.value, 10),
        name: selectedOpt.getAttribute('data-name'),
        category: selectedOpt.getAttribute('data-category'),
        batch_number: selectedOpt.getAttribute('data-batch') || 'N/A',
        expiry_date: selectedOpt.getAttribute('data-expiry') || 'N/A',
        current_stock: intVal(selectedOpt.getAttribute('data-stock'))
      };

      selectMedicine(med);
      searchInput.value = med.name;
    });
  }

  // Search medicines via API
  let debounceTimeout;
  if (searchInput) {
    searchInput.addEventListener('input', function () {
      clearTimeout(debounceTimeout);
      const query = searchInput.value.trim();

      debounceTimeout = setTimeout(() => {
        fetch(`/api/medicines/search/?q=${encodeURIComponent(query)}`)
          .then(res => res.json())
          .then(data => {
            renderSearchResults(data.results);
          })
          .catch(err => console.error('Search error:', err));
      }, 150);
    });

    searchInput.addEventListener('focus', function () {
      const query = searchInput.value.trim();
      fetch(`/api/medicines/search/?q=${encodeURIComponent(query)}`)
        .then(res => res.json())
        .then(data => renderSearchResults(data.results));
    });
  }

  function renderSearchResults(items) {
    searchResults.innerHTML = '';
    if (!items || items.length === 0) {
      searchResults.innerHTML = '<div class="list-group-item text-muted text-center py-2">No matching medicines found</div>';
      searchResults.classList.remove('d-none');
      return;
    }

    items.forEach(med => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'list-group-item list-group-item-action d-flex justify-content-between align-items-center py-2';
      const isAvailable = med.current_stock > 0;
      
      const batchStr = med.batch_number && med.batch_number !== 'N/A' ? `Batch: ${med.batch_number}` : '';
      const expStr = med.expiry_date && med.expiry_date !== 'N/A' ? `Exp: ${med.expiry_date}` : '';
      const metaStr = [batchStr, expStr].filter(Boolean).join(' | ');

      btn.innerHTML = `
        <div>
          <strong class="text-dark">${escapeHtml(med.name)}</strong>
          <span class="badge badge-category ms-2">${escapeHtml(med.category)}</span>
          ${metaStr ? `<small class="text-muted d-block fs-7">${escapeHtml(metaStr)}</small>` : ''}
        </div>
        <span class="badge ${isAvailable ? 'bg-success-subtle text-success border border-success' : 'bg-danger-subtle text-danger border border-danger'} fs-7">
          Stock: ${med.current_stock}
        </span>
      `;

      btn.addEventListener('click', function () {
        selectMedicine(med);
        searchResults.classList.add('d-none');
        if (dropdownSelect) dropdownSelect.value = med.id;
      });

      searchResults.appendChild(btn);
    });

    searchResults.classList.remove('d-none');
  }

  // Hide search results when clicking outside
  document.addEventListener('click', function (e) {
    if (searchInput && searchResults && !searchInput.contains(e.target) && !searchResults.contains(e.target)) {
      searchResults.classList.add('d-none');
    }
  });

  function selectMedicine(med) {
    currentSelectedMed = med;
    if (searchInput) searchInput.value = med.name;
    selectedMedName.textContent = med.name;
    
    if (selectedMedBatchExp) {
      const bStr = med.batch_number && med.batch_number !== 'N/A' ? `Batch: ${med.batch_number}` : '';
      const eStr = med.expiry_date && med.expiry_date !== 'N/A' ? `Exp: ${med.expiry_date}` : '';
      selectedMedBatchExp.textContent = [bStr, eStr].filter(Boolean).join(' | ');
    }

    medQtyInput.disabled = false;
    if (!medQtyInput.value || intVal(medQtyInput.value) <= 0) {
      medQtyInput.value = 1;
    }

    if (med.current_stock <= 0) {
      selectedMedStock.className = 'text-danger fw-bold ms-2';
      selectedMedStock.textContent = 'Stock: 0 (Out of Stock - Update stock first)';
    } else {
      selectedMedStock.className = 'text-success fw-bold ms-2';
      selectedMedStock.textContent = `Available Stock: ${med.current_stock} units`;
    }

    medQtyInput.focus();
    medQtyInput.select();
  }

  // Set Qty directly (1, 5)
  document.querySelectorAll('.quick-qty-set').forEach(btn => {
    btn.addEventListener('click', function () {
      const setAmount = parseInt(this.getAttribute('data-qty'), 10) || 1;
      medQtyInput.value = setAmount;
      medQtyInput.focus();
    });
  });

  // Add Qty (+10, +50, +100, +500)
  document.querySelectorAll('.quick-qty-btn').forEach(btn => {
    btn.addEventListener('click', function () {
      const addAmount = parseInt(this.getAttribute('data-qty'), 10) || 0;
      let currentVal = parseInt(medQtyInput.value, 10) || 0;
      const targetVal = currentVal + addAmount;

      if (currentSelectedMed && targetVal > currentSelectedMed.current_stock) {
        showStockWarning(currentSelectedMed.name, currentSelectedMed.current_stock, targetVal);
        medQtyInput.value = currentSelectedMed.current_stock > 0 ? currentSelectedMed.current_stock : 1;
      } else {
        medQtyInput.value = targetVal;
      }
      medQtyInput.focus();
    });
  });

  addMedBtn.addEventListener('click', function () {
    if (!currentSelectedMed) {
      alert('Please select a medicine first from the dropdown or search box.');
      return;
    }

    const qty = intVal(medQtyInput.value);
    if (qty <= 0) {
      alert('Please enter a valid quantity greater than 0.');
      medQtyInput.focus();
      return;
    }

    // Trigger Warning Modal Pop-Up if quantity exceeds stock!
    if (qty > currentSelectedMed.current_stock) {
      showStockWarning(currentSelectedMed.name, currentSelectedMed.current_stock, qty);
      return;
    }

    // Check if already in receipt
    const existingIndex = receiptItems.findIndex(i => i.medicine_id === currentSelectedMed.id);
    if (existingIndex !== -1) {
      const newTotalQty = receiptItems[existingIndex].quantity + qty;
      if (newTotalQty > currentSelectedMed.current_stock) {
        showStockWarning(currentSelectedMed.name, currentSelectedMed.current_stock, newTotalQty);
        return;
      }
      receiptItems[existingIndex].quantity = newTotalQty;
    } else {
      receiptItems.push({
        medicine_id: currentSelectedMed.id,
        name: currentSelectedMed.name,
        category: currentSelectedMed.category,
        available_stock: currentSelectedMed.current_stock,
        quantity: qty
      });
    }

    // Reset selection input
    currentSelectedMed = null;
    if (searchInput) searchInput.value = '';
    if (dropdownSelect) dropdownSelect.value = '';
    selectedMedName.textContent = 'Select medicine above';
    if (selectedMedBatchExp) selectedMedBatchExp.textContent = '';
    selectedMedStock.textContent = '';
    medQtyInput.value = '1';

    renderReceiptTable();
  });

  function renderReceiptTable() {
    itemsTableBody.innerHTML = '';

    if (receiptItems.length === 0) {
      emptyRow.style.display = 'table-row';
      generateBtn.disabled = true;
      itemsJsonInput.value = '[]';
      if (stagedCountBadge) stagedCountBadge.textContent = 'Live Preview';
      return;
    }

    emptyRow.style.display = 'none';
    generateBtn.disabled = false;
    
    let totalQtySum = 0;

    receiptItems.forEach((item, idx) => {
      totalQtySum += item.quantity;
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td class="fw-bold text-center">${idx + 1}</td>
        <td>
          <div class="fw-bold text-dark">${escapeHtml(item.name)}</div>
          <small class="badge badge-category">${escapeHtml(item.category)}</small>
        </td>
        <td>
          <span class="badge bg-light text-dark border">In Stock: ${item.available_stock}</span>
        </td>
        <td style="width: 150px;">
          <input type="number" min="1" max="${item.available_stock}" class="form-control form-control-lg text-center fw-bold item-qty-input" data-index="${idx}" value="${item.quantity}">
        </td>
        <td class="text-end">
          <button type="button" class="btn btn-outline-danger btn-sm remove-item-btn" data-index="${idx}" title="Remove Item">
            <i class="fa-solid fa-trash-can"></i>
          </button>
        </td>
      `;
      itemsTableBody.appendChild(tr);
    });

    if (stagedCountBadge) {
      stagedCountBadge.textContent = `${receiptItems.length} Item(s) | Total: ${totalQtySum} Units`;
    }

    // Update hidden json input
    itemsJsonInput.value = JSON.stringify(receiptItems);

    // Add listener for inline quantity updates inside the table
    document.querySelectorAll('.item-qty-input').forEach(input => {
      input.addEventListener('change', function () {
        const index = parseInt(this.getAttribute('data-index'), 10);
        let newQty = intVal(this.value);

        if (newQty <= 0) newQty = 1;
        if (newQty > receiptItems[index].available_stock) {
          showStockWarning(receiptItems[index].name, receiptItems[index].available_stock, newQty);
          newQty = receiptItems[index].available_stock;
        }

        receiptItems[index].quantity = newQty;
        renderReceiptTable();
      });
    });

    // Add listener for remove item
    document.querySelectorAll('.remove-item-btn').forEach(btn => {
      btn.addEventListener('click', function () {
        const index = parseInt(this.getAttribute('data-index'), 10);
        receiptItems.splice(index, 1);
        renderReceiptTable();
      });
    });
  }

  function intVal(val) {
    const num = parseInt(val, 10);
    return isNaN(num) ? 0 : num;
  }

  function escapeHtml(str) {
    return str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
});
