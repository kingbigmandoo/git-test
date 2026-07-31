const slidePanel = document.getElementById('slidePanel');

function openSlidePanel() { 
    if (slidePanel) slidePanel.style.right = '0'; 
}

function closeSlidePanel() { 
    if (slidePanel) slidePanel.style.right = '-400px'; 
}