document.addEventListener('DOMContentLoaded', () => {
    
    // --- Initialize Users Data ---
    let users = JSON.parse(localStorage.getItem('registeredUsers'));

    if (!users) {
        users = [
            { id: 1, name: 'Alice Cooper', email: '9864114001', role: 'Admin', status: 'active', joined: 'Oct 24, 2023', avatar: 'A' },
            { id: 2, name: 'Bob Smith', email: 'No Phone', role: 'Employee', status: 'active', joined: 'Nov 12, 2023', avatar: 'B' },
            { id: 3, name: 'Charlie Davis', email: 'No Phone', role: 'Employee', status: 'suspended', joined: 'Jan 05, 2024', avatar: 'C' }
        ];
        localStorage.setItem('registeredUsers', JSON.stringify(users));
    }

    // --- DOM Elements ---
    const usersTableBody = document.getElementById('usersTableBody');
    const editModal = document.getElementById('editModal');
    const closeBtns = document.querySelectorAll('.close-modal');
    const editUserForm = document.getElementById('editUserForm');
    const addUserBtn = document.getElementById('addUserBtn');

    // --- Initialization ---
    renderTable();

    // --- Render Functions ---
    function renderTable() {
        usersTableBody.innerHTML = '';
        
        if (users.length === 0) {
            usersTableBody.innerHTML = `<div style="text-align:center; padding: 2rem;">No staff found.</div>`;
            return;
        }

        // We reverse the array to show newest first, consistent with a management dashboard.
        // Wait, just iterate normally.
        users.forEach(user => {
            const row = document.createElement('div');
            row.className = 'user-row';
            
            // Generate initials for avatar if it's just a letter, otherwise use standard.
            // On Image 2, the avatar is just the first letter.
            const initial = user.name.charAt(0).toUpperCase();
            
            const statusClass = user.status === 'active' ? 'active' : 'suspended';
            
            // The email field now acts as Phone Number based on the new modal
            // In image 1, permissions is shown as "1 of 13". 
            // In image 2, role is part of user contact data.
            
            row.innerHTML = `
                <div class="col-user">
                    <div class="avatar">${initial}</div>
                    <div>
                        <div class="user-name">${user.name}</div>
                        <!-- Provide data-role so mobile CSS can prepend it -->
                        <div class="user-contact" data-role="${user.role}">${user.email || 'No Phone'}</div>
                    </div>
                </div>
                <div class="col-role">
                    <span class="badge-role"><i class="fa-regular fa-user"></i> ${user.role.toUpperCase()}</span>
                </div>
                <div class="col-permissions">
                    ${user.permissions || '1 of 13'}
                </div>
                <div class="col-status">
                    <span class="badge-status ${statusClass}">${user.status}</span>
                </div>
                <div class="col-joined">
                    ${user.joined || '3/16/2026'}
                </div>
                <div class="col-actions">
                    <button class="action-btn edit-btn" data-id="${user.id}" title="Edit User">
                        <i class="fa-solid fa-pen"></i>
                    </button>
                    <button class="action-btn desktop-only reset-password-btn" data-id="${user.id}" title="Reset Password">
                        <i class="fa-solid fa-key"></i>
                    </button>
                    <button class="action-btn delete-btn" data-id="${user.id}" title="Delete User">
                        <i class="fa-regular fa-trash-can"></i>
                    </button>
                </div>
            `;
            
            usersTableBody.appendChild(row);
        });

        attachActionListeners();
    }

    function attachActionListeners() {
        document.querySelectorAll('.edit-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const id = parseInt(e.currentTarget.getAttribute('data-id'));
                openEditModal(id);
            });
        });

        document.querySelectorAll('.delete-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const id = parseInt(e.currentTarget.getAttribute('data-id'));
                if(confirm('Are you sure you want to delete this staff member?')) {
                    users = users.filter(u => u.id !== id);
                    localStorage.setItem('registeredUsers', JSON.stringify(users));
                    renderTable();
                }
            });
        });

        document.querySelectorAll('.reset-password-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const id = parseInt(e.currentTarget.getAttribute('data-id'));
                const userIndex = users.findIndex(u => u.id === id);
                if (userIndex !== -1) {
                    const newPassword = prompt(`Reset Password for ${users[userIndex].name}:\nEnter new password below:`);
                    if (newPassword !== null && newPassword.trim() !== "") {
                        users[userIndex].password = newPassword.trim();
                        localStorage.setItem('registeredUsers', JSON.stringify(users));
                        alert('Password updated successfully!');
                    }
                }
            });
        });

    }

    // --- Modal Logic ---
    function openEditModal(id) {
        const user = users.find(u => u.id === id);
        if(!user) return;

        document.getElementById('editUserId').value = user.id;
        document.getElementById('editUserName').value = user.name;
        document.getElementById('editUserEmail').value = user.email || '';
        document.getElementById('editUserRole').value = user.role;
        document.getElementById('editUsername').value = user.username || '';
        document.getElementById('editPassword').value = ''; // Don't show password
        document.getElementById('editPermissions').value = user.permissions || '1 of 13';
        document.getElementById('editUserStatus').value = user.status || 'active';

        document.getElementById('modalTitle').textContent = 'Edit Staff';
        document.getElementById('modalSubtitle').textContent = 'Update details for this employee.';
        document.getElementById('submitModalBtn').textContent = 'Save Changes';
        
        editModal.classList.add('active');
    }

    function openAddModal() {
        document.getElementById('editUserForm').reset();
        document.getElementById('editUserId').value = '';
        
        document.getElementById('modalTitle').textContent = 'Add New Staff';
        document.getElementById('modalSubtitle').textContent = 'Create login credentials for a new employee.';
        document.getElementById('submitModalBtn').textContent = 'Create Account';
        
        editModal.classList.add('active');
    }

    function closeModal() {
        editModal.classList.remove('active');
    }

    closeBtns.forEach(btn => btn.addEventListener('click', closeModal));
    addUserBtn.addEventListener('click', openAddModal);

    editUserForm.addEventListener('submit', (e) => {
        e.preventDefault();
        
        const id = document.getElementById('editUserId').value;
        const name = document.getElementById('editUserName').value;
        const email = document.getElementById('editUserEmail').value; // Acts as Phone
        const role = document.getElementById('editUserRole').value;
        const username = document.getElementById('editUsername').value;
        const permissions = document.getElementById('editPermissions').value || '1 of 13';
        const status = document.getElementById('editUserStatus').value;

        if (id) {
            // Edit existing
            const index = users.findIndex(u => u.id === parseInt(id));
            if(index !== -1) {
                users[index] = { ...users[index], name, email, role, username, permissions, status };
            }
        } else {
            // Add new
            const newId = users.length > 0 ? Math.max(...users.map(u => u.id)) + 1 : 1;
            users.push({
                id: newId,
                name,
                email,
                role,
                username,
                permissions,
                status,
                joined: new Date().toLocaleDateString('en-US', { month: '2-digit', day: '2-digit', year: 'numeric' })
            });
        }

        localStorage.setItem('registeredUsers', JSON.stringify(users));

        closeModal();
        renderTable();
    });
});
