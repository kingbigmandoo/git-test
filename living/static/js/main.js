// ==========================================
// 1. 우측 슬라이드 패널 조작 코드
// ==========================================
const slidePanel = document.getElementById('slidePanel');

function openSlidePanel() { 
    if (slidePanel) slidePanel.style.right = '0'; 
}

function closeSlidePanel() { 
    if (slidePanel) slidePanel.style.right = '-400px'; 
}


// ==========================================
// 2. 페이지 전환 스크립트
// ==========================================
function switchPage(pageName) {
    const pages = document.querySelectorAll('.page');
    pages.forEach(p => p.classList.remove('active'));

    const target = document.getElementById(pageName + '-page');
    if (target) {
        target.classList.add('active');
        window.scrollTo(0, 0);
    }
}


// ==========================================
// 3. 햄버거 메뉴 닫기
// ==========================================
function closeSide() {
    const sideMenu = document.getElementById('sideMenu');
    if (sideMenu) {
        sideMenu.classList.remove('active');
    }
}


// ==========================================
// 4. 인테리어 우측 세로 슬라이드 토글 & 스크롤
// ==========================================
function toggleVerticalPanel() {
    const panel = document.getElementById('verticalSliderPanel');
    if (panel) {
        panel.classList.toggle('active');
    }
}

function scrollVertical(direction) {
    const list = document.getElementById('vSliderList');
    if (list) {
        list.scrollTop += direction * 82;
    }
}


// ==========================================
// 5. 메인 배너 슬라이드 동작
// ==========================================
let currentSlide = 0;
const totalSlides = 3;

function moveSlide(direction) {
    const bannerTrack = document.getElementById('bannerTrack');
    if (!bannerTrack) return;

    currentSlide = (currentSlide + direction + totalSlides) % totalSlides;
    bannerTrack.style.transform = `translateX(-${currentSlide * 33.333}%)`;
}


// ==========================================
// 6. 이케아 DB 데이터 불러오기 & 화면 렌더링
// ==========================================
function loadIkeaProducts() {
    fetch('/api/products')
        .then(response => response.json())
        .then(products => {
            const container = document.getElementById('ikea-product-list');
            if (!container) return;

            if (products.length === 0) {
                container.innerHTML = '<p style="grid-column: 1/-1; text-align: center; padding: 40px;">등록된 가구 DB 데이터가 없습니다.</p>';
                return;
            }

            container.innerHTML = products.map(item => {
                const name = item.name || item.title || '이케아 상품';
                const price = item.price || '가격 변동';
                const img = item.image_url || item.img || 'https://picsum.photos/300/260';

                return `
                    <div class="grid-item" style="height:auto; cursor:pointer;" onclick="openDetail('${name}', '${price}', '${img}')">
                        <img src="${img}" style="height:220px; object-fit:cover;" onerror="this.src='https://picsum.photos/300/260'">
                        <p style="font-size:12px; color:#666; margin-top:8px;">IKEA</p>
                        <p style="font-size:14px; font-weight:bold;">${name}</p>
                        <p style="font-size:14px; margin-top:4px;">
                            <span style="font-weight:bold; color:#007bff;">${price}</span>
                        </p>
                    </div>
                `;
            }).join('');
        })
        .catch(err => {
            console.error("데이터 로드 실패:", err);
        });
}


// ==========================================
// 7. 상품 클릭 시 상세 페이지 데이터 바인딩
// ==========================================
function openDetail(name, price, img) {
    const detailTitle = document.getElementById('detail-title');
    const detailPrice = document.getElementById('detail-price');
    const detailTotalPrice = document.getElementById('detail-total-price');
    const detailImg = document.getElementById('detail-img');
    
    if (detailTitle) detailTitle.innerText = name;
    if (detailPrice) detailPrice.innerText = price;
    if (detailTotalPrice) detailTotalPrice.innerText = `${price} (1개)`;
    if (detailImg) detailImg.src = img;
    
    // 장바구니 및 결제 페이지 연동
    const cartTitle = document.getElementById('cart-item-title');
    const cartPrice = document.getElementById('cart-item-price');
    const checkoutPrice = document.getElementById('checkout-price');

    if (cartTitle) cartTitle.innerHTML = `<strong>${name}</strong> 상품이 장바구니에 담겼습니다.`;
    if (cartPrice) cartPrice.innerText = `상품금액: ${price}`;
    if (checkoutPrice) checkoutPrice.innerText = price;

    switchPage('detail');
}


// ==========================================
// 8. DOM 로드 완료 후 이벤트 바인딩 & 자동 슬라이드 & 데이터 로드
// ==========================================
document.addEventListener('DOMContentLoaded', () => {
    const hamburgerBtn = document.getElementById('hamburgerBtn');
    const sideMenu = document.getElementById('sideMenu');
    const closeBtn = document.getElementById('closeBtn');

    if (hamburgerBtn && sideMenu) {
        hamburgerBtn.addEventListener('click', () => {
            sideMenu.classList.add('active');
        });
    }

    if (closeBtn) {
        closeBtn.addEventListener('click', () => {
            closeSide();
        });
    }

    // 자동 배너 슬라이드 (4초 간격)
    setInterval(() => {
        moveSlide(1);
    }, 4000);

    // 가구 DB 데이터 가져오기 실행
    loadIkeaProducts();
});