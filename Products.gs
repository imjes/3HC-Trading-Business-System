/*** ============ GLOBAL PRICING SETTINGS ============ ***/
function getPricingSettings() {
  const props = PropertiesService.getScriptProperties();
  return {
    ProcessingFee: Number(props.getProperty('GLOBAL_PROCESSING_FEE') || 6),
    Markup: Number(props.getProperty('GLOBAL_MARKUP') || 140),
    BasePricePct: Number(props.getProperty('GLOBAL_BASE_PRICE_PCT') || 716.67)
  };
}

function savePricingSettings(settings) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Not allowed');
  
  const props = PropertiesService.getScriptProperties();
  props.setProperty('GLOBAL_PROCESSING_FEE', String(Number(settings.ProcessingFee) || 0));
  props.setProperty('GLOBAL_MARKUP', String(Number(settings.Markup) || 0));
  props.setProperty('GLOBAL_BASE_PRICE_PCT', String(Number(settings.BasePricePct) || 0));
  
  audit_('Products', 'updateSettings', 'GLOBAL', settings);
  return { ok: true };
}

/*** ============ PRODUCTS ============ ***/

function product_list() {
  guard_('products');
  const rows = readAll_('Products');
  const settings = getPricingSettings();
  
  return rows.map(p => {
    const cost = Number(p.Cost) || 0;
    
    // Calculate Real Selling Price
    const markupAmount = cost * (settings.Markup / 100);
    const finalPrice = cost + markupAmount + settings.ProcessingFee;

    // Calculate Base Price
    const basePrice = cost + (cost * (settings.BasePricePct / 100));

    // Force status to Active if missing or blank
    const status = (p.Status === 'Inactive') ? 'Inactive' : 'Active';

    return Object.assign({}, p, {
      Status: status,
      BasePrice: Math.round(basePrice),
      FinalPrice: Math.round(finalPrice)
    });
  });
}

function product_list_lite() {
  const c = getContext_();
  if (c.role === 'employee' || c.role === 'guest') return [];
  
  const rows = product_list(); 
  return rows.map(p => ({ 
    ID: p.ID, 
    SKU: p.SKU,
    Name: p.Name, 
    Cost: p.Cost,         // <-- ADDED COST HERE
    Price: p.BasePrice, 
    FinalPrice: p.FinalPrice, 
    Stock: Number(p.Stock) || 0 // <-- Use actual stock, fallback to 0
  }));
}

function product_save(rec) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Not allowed');
  
  // ALWAYS default to Active for new products
  if (!rec.ID) {
    rec.ID = newId_();
    rec.Status = 'Active';
    appendRow_('Products', rec);
    audit_('Products', 'create', rec.ID, { name: rec.Name, sku: rec.SKU });
  } else {
    updateRowById_('Products', rec.ID, rec);
    audit_('Products', 'update', rec.ID, { name: rec.Name, sku: rec.SKU });
  }
  return { ok: true };
}

function product_delete(id) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Not allowed');
  audit_('Products', 'delete', id, {});
  return deleteRowById_('Products', id);
}

function product_toggleStatus(id, newStatus) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Not allowed');
  updateRowById_('Products', id, { Status: newStatus });
  audit_('Products', 'updateStatus', id, { status: newStatus });
  return { ok: true };
}