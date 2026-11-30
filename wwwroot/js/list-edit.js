'use strict';
document.addEventListener('submit', async e => {
    const form = e.target;
    if (!form.matches('.sp-editor')) return;
    e.preventDefault();
    const button = form.querySelector('button');
    const message = form.querySelector('.sp-edit-message');
    if (button.disabled) return;
    const data = new FormData(form);
    button.disabled = true;
    message.textContent = 'Enregistrement...';
    try {
        const response = await fetch(form.action, {method: 'POST', body: data, credentials: 'same-origin', redirect: 'error'});
        if (!response.ok) {
            message.textContent = response.status === 412 ? 'La ligne a change. Actualisez.' : 'Modification refusee (' + response.status + ').';
            return;
        }
        const result = await response.json();
        if (result.success !== true) throw new Error('Invalid response');
        location.reload();
    } catch { message.textContent = 'Resultat incertain. Actualisez avant de reessayer.'; }
    finally { button.disabled = false; }
});
