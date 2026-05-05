import { useEffect, useMemo, useState } from "react";

/**
 * GOOGLE SHEETS SCRIPT:
 * function doPost(e) {
 * try {
 * var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
 * var data = JSON.parse(e.postData.contents);
 * data.items.forEach(function(item) {
 * sheet.appendRow([
 * new Date(), data.orderId, data.name, data.phone, data.address,
 * data.division, data.district, item.name, item.unitPrice,
 * item.qty, item.lineTotal, data.grandTotal
 * ]);
 * });
 * return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
 * } catch (err) {
 * return ContentService.createTextOutput("Error: " + err).setMimeType(ContentService.MimeType.TEXT);
 * }
 * }
 */

const GOOGLE_SCRIPT_URL =
  "https://script.google.com/macros/s/AKfycbyapmh36K4FA9YegjNLzBOU5Lnqc39bddMRvV2mT3gpsy9J7DVJDdDPAIyGfPvr0B3a/exec";

// --- Custom Inline SVG Icons ---
const Icon = ({ name, className = "w-5 h-5" }) => {
  const icons = {
    // High-Precision Taka Symbol
    taka: (
      <text
        x="50%"
        y="55%"
        dominantBaseline="middle"
        textAnchor="middle"
        fontSize="18"
        fontWeight="900"
        fill="currentColor"
        style={{ fontFamily: "serif" }}
      >
        ৳
      </text>
    ),
    shoppingBag: (
      <>
        <path d="M6 2 3 6v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V6l-3-4Z" />
        <path d="M3 6h18" />
        <path d="M16 10a4 4 0 0 1-8 0" />
      </>
    ),
    shoppingCart: (
      <>
        <circle cx="8" cy="21" r="1" />
        <circle cx="19" cy="21" r="1" />
        <path d="M2.05 2.05h2l2.66 12.42a2 2 0 0 0 2 1.58h9.78a2 2 0 0 0 1.95-1.57l1.65-7.43H5.12" />
      </>
    ),
    plus: (
      <>
        <path d="M12 5v14" />
        <path d="M5 12h14" />
      </>
    ),
    minus: <path d="M5 12h14" />,
    x: (
      <>
        <path d="M18 6 6 18" />
        <path d="M6 6l12 12" />
      </>
    ),
    filter: <polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3" />,
    star: (
      <polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2" />
    ),
    checkCircle: (
      <>
        <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14" />
        <polyline points="22 4 12 14.01 9 11.01" />
      </>
    ),
    truck: (
      <>
        <rect width="16" height="13" x="2" y="6" rx="2" />
        <path d="M16 8h4l3 3v5h-7V8Z" />
        <circle cx="5.5" cy="18.5" r="2.5" />
        <circle cx="18.5" cy="18.5" r="2.5" />
      </>
    ),
    shieldCheck: (
      <>
        <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10Z" />
        <path d="m9 12 2 2 4-4" />
      </>
    ),
    heart: (
      <path d="M19 14c1.49-1.46 3-3.21 3-5.5A5.5 5.5 0 0 0 16.5 3c-1.76 0-3 .5-4.5 2-1.5-1.5-2.74-2-4.5-2A5.5 5.5 0 0 0 2 8.5c0 2.3 1.5 4.05 3 5.5l7 7Z" />
    ),
    arrowRight: (
      <>
        <path d="M5 12h14" />
        <path d="M12 5l7 7-7 7" />
      </>
    ),
    arrowLeft: (
      <>
        <path d="M19 12H5" />
        <path d="M12 19l-7-7 7-7" />
      </>
    ),
    instagram: (
      <>
        <rect width="20" height="20" x="2" y="2" rx="5" ry="5" />
        <path d="M16 11.37A4 4 0 1 1 12.63 8 4 4 0 0 1 16 11.37z" />
        <line x1="17.5" x2="17.51" y1="6.5" y2="6.5" />
      </>
    ),
    facebook: (
      <path d="M18 2h-3a5 5 0 0 0-5 5v3H7v4h3v8h4v-8h3l1-4h-4V7a1 1 0 0 1 1-1h3z" />
    ),
    package: (
      <>
        <path d="m7.5 4.21 4.5 2.66 4.5-2.66" />
        <path d="m7.5 19.79 4.5-2.66 4.5 2.66" />
        <path d="m21 15.89-9 5.33-9-5.33V8.11l9-5.33 9 5.33Z" />
        <path d="m12 11.21 9-5.32" />
        <path d="M12 21.21V11.21" />
        <path d="m12 11.21-9-5.32" />
        <path d="M3.27 6.96 12 12.01l8.73-5.05" />
        <path d="M12 22.08V12" />
      </>
    ),
  };
  return (
    <svg
      xmlns="http://www.w3.org/2000/svg"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
    >
      {icons[name]}
    </svg>
  );
};

const BD_GEOGRAPHY = {
  Dhaka: [
    "Dhaka",
    "Gazipur",
    "Narayanganj",
    "Tangail",
    "Faridpur",
    "Manikganj",
    "Munshiganj",
    "Narsingdi",
    "Rajbari",
    "Shariatpur",
    "Gopalganj",
    "Kishoreganj",
    "Madaripur",
  ],
  Chattogram: [
    "Chattogram",
    "Cox's Bazar",
    "Cumilla",
    "Feni",
    "Brahmanbaria",
    "Rangamati",
    "Noakhali",
    "Chandpur",
    "Lakshmipur",
    "Khagrachhari",
    "Bandarban",
  ],
  Sylhet: ["Sylhet", "Moulvibazar", "Habiganj", "Sunamganj"],
  Rajshahi: [
    "Rajshahi",
    "Bogura",
    "Pabna",
    "Naogaon",
    "Joypurhat",
    "Chapai Nawabganj",
    "Natore",
    "Sirajganj",
  ],
  Khulna: [
    "Khulna",
    "Jashore",
    "Satkhira",
    "Bagerhat",
    "Kushtia",
    "Magura",
    "Meherpur",
    "Narail",
    "Chuadanga",
    "Jhenaidah",
  ],
  Barishal: [
    "Barishal",
    "Bhola",
    "Patuakhali",
    "Pirojpur",
    "Jhalokati",
    "Barguna",
  ],
  Rangpur: [
    "Rangpur",
    "Dinajpur",
    "Kurigram",
    "Gaibandha",
    "Nilphamari",
    "Panchagarh",
    "Thakurgaon",
    "Lalmonirhat",
  ],
  Mymensingh: ["Mymensingh", "Jamalpur", "Netrokona", "Sherpur"],
};

const PRODUCTS = [
  {
    id: 1,
    name: "Pro Wireless ANC Headphones",
    price: 18500,
    category: "Electronics",
    badge: "New",
    rating: 4.8,
    image:
      "https://images.unsplash.com/photo-1505740420928-5e560c06d30e?auto=format&fit=crop&q=80&w=600",
    description:
      "Experience pure sound with our flagship noise-canceling headphones. Featuring industry-leading ANC technology, 40-hour battery life, and ultra-soft protein leather ear pads for all-day comfort.",
    specs: [
      "Active Noise Cancellation",
      "40-Hour Battery Life",
      "Bluetooth 5.2",
      "Hi-Res Audio Certified",
    ],
  },
  {
    id: 2,
    name: "Midnight Leather Chronograph",
    price: 12500,
    category: "Accessories",
    badge: "Hot",
    rating: 4.9,
    image:
      "https://images.unsplash.com/photo-1523275335684-37898b6baf30?auto=format&fit=crop&q=80&w=600",
    description:
      "A timeless masterpiece for the modern explorer. Crafted with genuine Italian leather and a sapphire crystal face, this chronograph combines classic aesthetics with modern reliability.",
    specs: [
      "Water Resistant 5ATM",
      "Italian Leather Strap",
      "Sapphire Glass",
      "Japanese Quartz Movement",
    ],
  },
  {
    id: 3,
    name: "Ergonomic Mesh Pro Chair",
    price: 24000,
    category: "Furniture",
    badge: "",
    rating: 4.7,
    image:
      "https://images.unsplash.com/photo-1592078615290-033ee584e267?auto=format&fit=crop&q=80&w=600",
    description:
      "Reimagine your workspace. Designed for ultimate lumbar support, our breathable mesh chair adjusts to your body's natural movement, keeping you productive and comfortable during long hours.",
    specs: [
      "3D Adjustable Armrests",
      "Breathable Mesh Back",
      "Weight-Activated Recline",
      "Aluminum Base",
    ],
  },
  {
    id: 4,
    name: "Ultra-Fast Wireless Charger",
    price: 4500,
    category: "Electronics",
    badge: "Sale",
    rating: 4.5,
    image:
      "https://images.unsplash.com/photo-1583863788434-e58a36330cf0?auto=format&fit=crop&q=80&w=600",
    description:
      "Power up without the wires. This Qi-certified 15W fast charger features an elegant fabric top and a weighted base to prevent sliding. Compatible with all major smartphones.",
    specs: [
      "15W Fast Charge",
      "Qi-Certified",
      "Overheat Protection",
      "Braided USB-C Cable Included",
    ],
  },
  {
    id: 5,
    name: "Artisan Ceramic Kettle",
    price: 3200,
    category: "Home",
    badge: "New",
    rating: 4.6,
    image:
      "https://images.unsplash.com/photo-1520970014086-2208d157c9e2?auto=format&fit=crop&q=80&w=600",
    description:
      "Elevate your morning ritual. This handcrafted ceramic kettle features a precision gooseneck spout for the perfect pour-over coffee or tea. A beautiful addition to any kitchen counter.",
    specs: [
      "1.2L Capacity",
      "Hand-Painted Finish",
      "Precision Spout",
      "Auto Shut-Off",
    ],
  },
  {
    id: 6,
    name: "Compact Mechanical Keyboard",
    price: 9500,
    category: "Electronics",
    badge: "New",
    rating: 4.9,
    image:
      "https://images.unsplash.com/photo-1511467687858-23d96c32e4ae?auto=format&fit=crop&q=80&w=600",
    description:
      "The ultimate typing experience in a compact 65% form factor. Features hot-swappable switches, PBT keycaps, and customizable RGB lighting to match your desktop aesthetic.",
    specs: [
      "Hot-Swappable Switches",
      "RGB Backlighting",
      "PBT Double-Shot Caps",
      "Aluminum Frame",
    ],
  },
  {
    id: 7,
    name: "Scandinavian Oak Desk",
    price: 48000,
    category: "Furniture",
    badge: "",
    rating: 4.8,
    image:
      "https://images.unsplash.com/photo-1518455027359-f3f8164ba6bd?auto=format&fit=crop&q=80&w=600",
    description:
      "Clean lines meet organic materials. Our solid oak desk is a testament to minimalist design. It features built-in cable management and two hidden drawers for a clutter-free environment.",
    specs: [
      "Solid White Oak",
      "Cable Management Tray",
      "Soft-Close Drawers",
      "Natural Oil Finish",
    ],
  },
  {
    id: 8,
    name: "Minimalist Canvas Backpack",
    price: 6800,
    category: "Accessories",
    badge: "Eco",
    rating: 4.4,
    image:
      "https://images.unsplash.com/photo-1548036328-c9fa89d128fa?auto=format&fit=crop&q=80&w=600",
    description:
      "Your perfect daily companion. Made from recycled waterproof canvas, this backpack fits a 16-inch laptop and all your essentials while maintaining a slim, stylish profile.",
    specs: [
      "Recycled Canvas",
      "16-inch Laptop Sleeve",
      "Waterproof Zippers",
      "Ergonomic Straps",
    ],
  },
  {
    id: 9,
    name: "Smart Ambient Light Bulb",
    price: 2400,
    category: "Home",
    badge: "Sale",
    rating: 4.3,
    image:
      "https://images.unsplash.com/photo-1550985616-10810253b84d?auto=format&fit=crop&q=80&w=600",
    description:
      "Set the mood with a tap. This smart bulb offers millions of colors and tunable white light. Control via smartphone or voice assistant for the perfect lighting throughout the day.",
    specs: [
      "16 Million Colors",
      "Voice Control Ready",
      "Dimmable",
      "Energy Efficient A+",
    ],
  },
];

export default function App() {
  const [view, setView] = useState("shop"); // 'shop', 'story', 'details'
  const [selectedProduct, setSelectedProduct] = useState(null);
  const [cart, setCart] = useState([]);
  const [isCartOpen, setIsCartOpen] = useState(false);
  const [isCheckoutOpen, setIsCheckoutOpen] = useState(false);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [progress, setProgress] = useState(0);
  const [orderStatus, setOrderStatus] = useState(null);
  const [activeCategory, setActiveCategory] = useState("All");
  const [lastOrderId, setLastOrderId] = useState("");

  const [formData, setFormData] = useState({
    name: "",
    phone: "",
    address: "",
    division: "",
    district: "",
  });

  const [phoneError, setPhoneError] = useState("");

  const categories = ["All", ...new Set(PRODUCTS.map((p) => p.category))];

  // Global Navigation Effect: Smoothly reset scroll to top on any view/filter change
  useEffect(() => {
    window.scrollTo({
      top: 0,
      behavior: "smooth",
    });
  }, [view, activeCategory, selectedProduct]);

  const filteredProducts = useMemo(() => {
    let base = PRODUCTS;
    if (activeCategory === "New Arrivals") {
      return base.filter((p) => p.badge === "New");
    }
    return activeCategory === "All"
      ? base
      : base.filter((p) => p.category === activeCategory);
  }, [activeCategory]);

  const addToCart = (product, qty = 1) => {
    setCart((prev) => {
      const existing = prev.find((item) => item.id === product.id);
      if (existing) {
        return prev.map((item) =>
          item.id === product.id
            ? { ...item, quantity: item.quantity + qty }
            : item,
        );
      }
      return [...prev, { ...product, quantity: qty }];
    });
  };

  const updateQuantity = (id, delta) => {
    setCart((prev) =>
      prev
        .map((item) => {
          if (item.id === id) {
            const newQty = Math.max(0, item.quantity + delta);
            return { ...item, quantity: newQty };
          }
          return item;
        })
        .filter((item) => item.quantity > 0),
    );
  };

  const formatPrice = (price) => {
    return new Intl.NumberFormat("en-BD").format(price);
  };

  const validatePhone = (value) => {
    const bdPhoneRegex = /^01[3-9]\d{8}$/;
    if (!value) return "Phone number is required";
    if (!value.startsWith("01")) return "Must start with 01";
    if (value.length !== 11) return "Must be exactly 11 digits";
    if (!bdPhoneRegex.test(value)) return "Invalid Bangladeshi number format";
    return "";
  };

  const handlePhoneChange = (e) => {
    const val = e.target.value.replace(/\D/g, "").slice(0, 11);
    setFormData({ ...formData, phone: val });
    setPhoneError(validatePhone(val));
  };

  const generateOrderId = () => {
    const now = new Date();
    const d = String(now.getDate()).padStart(2, "0");
    const m = String(now.getMonth() + 1).padStart(2, "0");
    const y = now.getFullYear();
    const serial = Math.floor(1000 + Math.random() * 9000);
    return `${d}${m}${y}-${serial}`;
  };

  const handleCheckout = async (e) => {
    e.preventDefault();
    if (validatePhone(formData.phone) || cart.length === 0) return;

    setIsSubmitting(true);
    setProgress(5);

    const progressInterval = setInterval(() => {
      setProgress((prev) => {
        if (prev >= 90) {
          clearInterval(progressInterval);
          return 90;
        }
        return prev + 5;
      });
    }, 100);

    const checkoutOrderId = generateOrderId();
    setLastOrderId(checkoutOrderId);

    const orderItems = cart.map((item) => ({
      name: item.name,
      unitPrice: `৳${formatPrice(item.price)}`,
      qty: item.quantity,
      lineTotal: `৳${formatPrice(item.price * item.quantity)}`,
    }));

    const orderData = {
      ...formData,
      orderId: checkoutOrderId,
      items: orderItems,
      grandTotal: `৳${formatPrice(cartTotal + (cartTotal > 10000 ? 0 : 150))}`,
    };

    try {
      await fetch(GOOGLE_SCRIPT_URL, {
        method: "POST",
        mode: "no-cors",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(orderData),
      });

      clearInterval(progressInterval);
      setProgress(100);

      setTimeout(() => {
        setOrderStatus("success");
        setCart([]);
        setFormData({
          name: "",
          phone: "",
          address: "",
          division: "",
          district: "",
        });
        setIsSubmitting(false);
      }, 500);
    } catch (error) {
      clearInterval(progressInterval);
      setOrderStatus("error");
      setIsSubmitting(false);
    }
  };

  const cartTotal = cart.reduce(
    (sum, item) => sum + item.price * item.quantity,
    0,
  );
  const cartItemsCount = cart.reduce((sum, item) => sum + item.quantity, 0);

  // LOGO & HOME NAVIGATION: Resets view and forces a smooth scroll
  const goHome = () => {
    // If already at Home and defaults, just scroll
    if (view === "shop" && activeCategory === "All" && !selectedProduct) {
      window.scrollTo({ top: 0, behavior: "smooth" });
    } else {
      setView("shop");
      setSelectedProduct(null);
      setActiveCategory("All");
      // The scroll is also handled by useEffect, but this ensures it happens immediately
      window.scrollTo({ top: 0, behavior: "smooth" });
    }
  };

  const viewProductDetails = (product) => {
    setSelectedProduct(product);
    setView("details");
  };

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-slate-900 font-sans selection:bg-indigo-100 overflow-x-hidden">
      {/* FIXED HEADER SECTION */}
      <header className="fixed top-0 left-0 right-0 z-50">
        <div className="bg-slate-900 text-white text-center py-2 px-4 text-[10px] sm:text-xs font-bold tracking-widest uppercase truncate">
          64 DISTRICT SHIPPING IN BANGLADESH! FREE DELIVERY OVER ৳10,000
        </div>

        <nav className="bg-white/90 backdrop-blur-xl border-b border-slate-200">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 h-16 sm:h-20 flex items-center justify-between">
            <button
              onClick={goHome}
              className="flex items-center gap-2 sm:gap-3 group transition-transform active:scale-95 shrink-0"
            >
              <div className="bg-indigo-600 p-1.5 sm:p-2.5 rounded-xl sm:rounded-2xl text-white group-hover:bg-indigo-700 transition-colors shadow-lg">
                <Icon name="shoppingBag" className="w-5 h-5 sm:w-6 sm:h-6" />
              </div>
              <span className="font-black text-lg sm:text-2xl tracking-tighter uppercase">
                LUMINA<span className="text-indigo-600">ST</span>
              </span>
            </button>

            <div className="hidden md:flex items-center gap-8 text-[10px] font-black text-slate-400 uppercase tracking-[0.2em]">
              <button
                onClick={goHome}
                className={`${
                  view === "shop" && activeCategory === "All"
                    ? "text-indigo-600"
                    : "hover:text-slate-900"
                } transition-colors`}
              >
                Shop
              </button>
              <button
                onClick={() => {
                  setView("shop");
                  setSelectedProduct(null);
                  setActiveCategory("New Arrivals");
                }}
                className={`${
                  view === "shop" && activeCategory === "New Arrivals"
                    ? "text-indigo-600"
                    : "hover:text-slate-900"
                } transition-colors`}
              >
                New Arrivals
              </button>
              <button
                onClick={() => {
                  setView("story");
                  setSelectedProduct(null);
                }}
                className={`${
                  view === "story" ? "text-indigo-600" : "hover:text-slate-900"
                } transition-colors`}
              >
                Story
              </button>
            </div>

            <button
              onClick={() => setIsCartOpen(true)}
              className="group relative flex items-center gap-2 bg-slate-50 hover:bg-white border border-slate-200 p-1.5 px-3 sm:p-2 sm:px-4 rounded-full transition-all hover:shadow-md"
            >
              <div className="bg-white p-1 rounded-full shadow-sm group-hover:bg-indigo-50 group-hover:text-indigo-600 transition-colors">
                <Icon name="shoppingCart" className="w-4 h-4 sm:w-5 sm:h-5" />
              </div>
              <span className="font-bold text-xs sm:text-sm hidden xs:inline">
                Bag
              </span>
              {cartItemsCount > 0 && (
                <span className="bg-indigo-600 text-white text-[10px] font-black w-4 h-4 sm:w-5 sm:h-5 flex items-center justify-center rounded-full">
                  {cartItemsCount}
                </span>
              )}
            </button>
          </div>
        </nav>
      </header>

      {/* MAIN WRAPPER */}
      <div className="pt-24 sm:pt-32">
        {view === "shop" ? (
          <>
            {/* Hero */}
            <section className="relative bg-white pt-10 pb-16 sm:pt-16 sm:pb-24 overflow-hidden text-center px-4">
              <div className="max-w-7xl mx-auto relative z-10">
                <div className="inline-flex items-center gap-2 bg-indigo-50 text-indigo-700 px-3 py-1 sm:px-4 sm:py-1.5 rounded-full text-[9px] sm:text-[10px] font-black uppercase tracking-widest mb-6 sm:mb-8 animate-bounce">
                  <Icon
                    name="star"
                    className="w-3 h-3 sm:w-3.5 sm:h-3.5 fill-current"
                  />{" "}
                  Crafted in Dhaka
                </div>
                <h1 className="text-4xl sm:text-5xl md:text-7xl lg:text-8xl font-black text-slate-950 mb-6 sm:mb-8 tracking-tighter leading-[1.05] sm:leading-[0.85]">
                  Elevate Your <br className="hidden sm:block" />{" "}
                  <span className="text-indigo-600">Lifestyle.</span>
                </h1>
                <p className="text-slate-500 text-sm sm:text-lg md:text-xl max-w-2xl mx-auto font-medium leading-relaxed mb-8 sm:mb-10">
                  {activeCategory === "New Arrivals"
                    ? "Explore our freshest drops. Handpicked quality for the minimalist connoisseur in Bangladesh."
                    : "Curated modern essentials for the conscious consumer. Experience high-end craftsmanship delivered nationwide."}
                </p>
                <button
                  onClick={() =>
                    document
                      .getElementById("products-grid")
                      .scrollIntoView({ behavior: "smooth" })
                  }
                  className="bg-slate-900 text-white px-10 py-5 rounded-full font-black text-base sm:text-lg hover:bg-indigo-600 transition-all shadow-xl active:scale-95"
                >
                  Shop Catalog
                </button>
              </div>
              <div className="absolute -top-24 -left-24 w-64 h-64 sm:w-96 sm:h-96 bg-indigo-50 rounded-full blur-3xl opacity-50" />
              <div className="absolute top-1/2 -right-24 w-48 h-48 sm:w-64 sm:h-64 bg-pink-50 rounded-full blur-3xl opacity-50" />
            </section>

            {/* Filters */}
            <div
              id="products-grid"
              className="sticky top-[64px] sm:top-[80px] z-30 bg-[#F8FAFC]/80 backdrop-blur-md border-b border-slate-200 py-3 sm:py-4"
            >
              <div className="max-w-7xl mx-auto px-4 flex items-center gap-3 sm:gap-4 overflow-x-auto no-scrollbar pb-1">
                <div className="flex items-center gap-1 sm:gap-2 text-slate-400 font-bold text-[9px] sm:text-[10px] uppercase tracking-widest mr-2 shrink-0">
                  <Icon name="filter" className="w-3.5 h-3.5 sm:w-4 sm:h-4" />{" "}
                  Filter
                </div>
                {categories.map((cat) => (
                  <button
                    key={cat}
                    onClick={() => setActiveCategory(cat)}
                    className={`px-4 py-2 sm:px-6 sm:py-2.5 rounded-full text-[10px] sm:text-xs font-black uppercase tracking-widest transition-all whitespace-nowrap ${
                      activeCategory === cat
                        ? "bg-indigo-600 text-white shadow-lg shadow-indigo-100"
                        : "bg-white text-slate-500 hover:text-slate-900 border border-slate-200"
                    }`}
                  >
                    {cat}
                  </button>
                ))}
              </div>
            </div>

            {/* Product Grid */}
            <main className="max-w-7xl mx-auto px-4 py-8 sm:py-16">
              {filteredProducts.length > 0 ? (
                <div className="grid grid-cols-1 xs:grid-cols-2 lg:grid-cols-3 gap-8 sm:gap-10">
                  {filteredProducts.map((product) => (
                    <div
                      key={product.id}
                      className="group flex flex-col animate-in fade-in slide-in-from-bottom-4 duration-500"
                    >
                      <div
                        onClick={() => viewProductDetails(product)}
                        className="relative aspect-[4/5] rounded-[1.5rem] sm:rounded-[2.5rem] overflow-hidden bg-slate-200 shadow-sm border border-slate-100 cursor-pointer"
                      >
                        {product.badge && (
                          <div className="absolute top-4 left-4 sm:top-6 sm:left-6 z-10 bg-white/95 backdrop-blur-md text-slate-900 px-3 py-1 sm:px-4 sm:py-1.5 rounded-full text-[9px] sm:text-[10px] font-black uppercase tracking-[0.1em] shadow-sm">
                            {product.badge}
                          </div>
                        )}
                        <img
                          src={product.image}
                          alt={product.name}
                          className="w-full h-full object-cover group-hover:scale-110 transition-transform duration-1000 ease-out"
                        />
                        <div className="absolute inset-0 bg-black/0 group-hover:bg-black/10 transition-colors duration-500" />

                        <button
                          onClick={(e) => {
                            e.stopPropagation();
                            addToCart(product);
                          }}
                          className="absolute bottom-4 left-4 right-4 sm:bottom-6 sm:left-6 sm:right-6 md:translate-y-4 md:opacity-0 group-hover:translate-y-0 group-hover:opacity-100 transition-all duration-300 bg-white text-slate-900 py-3 sm:py-5 rounded-2xl sm:rounded-[1.5rem] font-black uppercase text-[9px] sm:text-[10px] tracking-widest flex items-center justify-center gap-2 shadow-2xl active:scale-95"
                        >
                          <Icon
                            name="plus"
                            className="w-3.5 h-3.5 sm:w-4 sm:h-4"
                          />{" "}
                          Add to Bag
                        </button>
                      </div>
                      <div className="mt-4 sm:mt-8 px-1 sm:px-2">
                        <div className="flex justify-between items-start mb-1 sm:mb-2">
                          <span className="text-[9px] sm:text-[10px] font-black text-indigo-600 uppercase tracking-widest">
                            {product.category}
                          </span>
                          <div className="flex items-center gap-1 text-[9px] sm:text-[10px] font-bold text-slate-400 bg-slate-50 px-1.5 py-0.5 sm:px-2 sm:py-1 rounded-lg">
                            <Icon
                              name="star"
                              className="w-2.5 h-2.5 fill-yellow-400 text-yellow-400"
                            />{" "}
                            {product.rating}
                          </div>
                        </div>
                        <h3
                          onClick={() => viewProductDetails(product)}
                          className="text-base sm:text-xl font-bold text-slate-900 group-hover:text-indigo-600 transition-colors leading-tight mb-1 sm:mb-2 cursor-pointer"
                        >
                          {product.name}
                        </h3>
                        <div className="flex items-center gap-1">
                          <Icon
                            name="taka"
                            className="w-4 h-4 sm:w-5 sm:h-5 text-slate-400 font-black"
                          />
                          <p className="text-lg sm:text-2xl font-black text-slate-950 leading-none">
                            {formatPrice(product.price)}
                          </p>
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              ) : (
                <div className="text-center py-16 sm:py-20 bg-white rounded-[2rem] border border-slate-200 shadow-sm mx-auto max-w-lg">
                  <Icon
                    name="package"
                    className="mx-auto text-slate-200 w-12 h-12 mb-6"
                  />
                  <h3 className="text-xl sm:text-2xl font-black text-slate-900">
                    No products found
                  </h3>
                  <button
                    onClick={goHome}
                    className="mt-6 font-bold text-indigo-600 underline underline-offset-8 text-[10px] uppercase tracking-widest"
                  >
                    Clear filters
                  </button>
                </div>
              )}
            </main>
          </>
        ) : view === "details" && selectedProduct ? (
          /* PRODUCT DETAILS PAGE */
          <div className="max-w-7xl mx-auto px-4 sm:px-6 py-8 sm:py-12 animate-in fade-in slide-in-from-bottom-4 duration-500">
            <button
              onClick={goHome}
              className="flex items-center gap-2 text-[10px] font-black uppercase tracking-widest text-slate-400 hover:text-indigo-600 mb-8 sm:mb-12 transition-colors group"
            >
              <Icon
                name="arrowLeft"
                className="w-4 h-4 group-hover:-translate-x-1 transition-transform"
              />
              Back to Catalog
            </button>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-12 sm:gap-20 items-start">
              <div className="aspect-[4/5] rounded-[2rem] sm:rounded-[3rem] overflow-hidden bg-slate-100 shadow-2xl border border-slate-200">
                <img
                  src={selectedProduct.image}
                  alt={selectedProduct.name}
                  className="w-full h-full object-cover"
                />
              </div>

              <div className="space-y-8 sm:space-y-12">
                <div className="space-y-4 sm:space-y-6">
                  <div className="flex items-center gap-3">
                    <span className="text-[10px] sm:text-xs font-black text-indigo-600 uppercase tracking-[0.3em]">
                      {selectedProduct.category}
                    </span>
                    {selectedProduct.badge && (
                      <span className="bg-slate-900 text-white px-3 py-1 rounded-full text-[9px] font-black uppercase tracking-widest">
                        {selectedProduct.badge}
                      </span>
                    )}
                  </div>
                  <h1 className="text-4xl sm:text-6xl font-black tracking-tighter leading-none text-slate-950">
                    {selectedProduct.name}
                  </h1>
                  <div className="flex items-center gap-4">
                    <div className="flex items-center gap-1.5 bg-slate-50 px-3 py-1.5 rounded-xl border border-slate-100">
                      <Icon
                        name="star"
                        className="w-4 h-4 fill-yellow-400 text-yellow-400"
                      />
                      <span className="font-bold text-sm">
                        {selectedProduct.rating}
                      </span>
                    </div>
                    <span className="text-slate-400 text-xs font-bold uppercase tracking-widest">
                      Premium Quality Assured
                    </span>
                  </div>
                  <div className="flex items-center gap-2">
                    <Icon
                      name="taka"
                      className="w-8 h-8 sm:w-10 sm:h-10 text-slate-400 font-black"
                    />
                    <p className="text-4xl sm:text-5xl font-black text-slate-950 tracking-tight leading-none">
                      {formatPrice(selectedProduct.price)}
                    </p>
                  </div>
                </div>

                <div className="h-px bg-slate-200" />

                <div className="space-y-6">
                  <h3 className="text-[10px] font-black text-slate-400 uppercase tracking-[0.3em]">
                    Description
                  </h3>
                  <p className="text-base sm:text-lg text-slate-600 leading-relaxed font-medium">
                    {selectedProduct.description}
                  </p>
                </div>

                <div className="space-y-6">
                  <h3 className="text-[10px] font-black text-slate-400 uppercase tracking-[0.3em]">
                    Specifications
                  </h3>
                  <ul className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    {selectedProduct.specs.map((spec, i) => (
                      <li
                        key={i}
                        className="flex items-center gap-3 text-sm font-bold text-slate-700"
                      >
                        <div className="w-1.5 h-1.5 rounded-full bg-indigo-600 shrink-0" />
                        {spec}
                      </li>
                    ))}
                  </ul>
                </div>

                <div className="pt-6 sm:pt-10">
                  <button
                    onClick={() => addToCart(selectedProduct)}
                    className="w-full bg-slate-900 text-white py-5 sm:py-6 rounded-2xl sm:rounded-[2rem] font-black text-lg sm:text-xl hover:bg-indigo-600 transition-all shadow-xl active:scale-95 flex items-center justify-center gap-4"
                  >
                    Add to Bag <Icon name="plus" className="w-6 h-6" />
                  </button>
                </div>
              </div>
            </div>
          </div>
        ) : (
          /* STORY PAGE WITH COOL VISUALS */
          <section className="bg-slate-950 min-h-screen pt-12 pb-20 sm:pt-16 sm:pb-32 overflow-hidden text-white">
            <div className="max-w-5xl mx-auto px-4 sm:px-6 relative">
              <div className="absolute -top-40 -left-20 w-96 h-96 bg-indigo-600/20 rounded-full blur-[120px] pointer-events-none" />
              <div className="absolute top-1/2 -right-40 w-96 h-96 bg-pink-600/20 rounded-full blur-[120px] pointer-events-none" />

              <div className="relative z-10 text-center mb-16 sm:mb-24">
                <span className="text-[10px] font-black text-indigo-400 uppercase tracking-[0.4em] mb-4 sm:mb-6 block animate-pulse">
                  Our Origin Story
                </span>
                <h1 className="text-4xl sm:text-7xl lg:text-8xl font-black tracking-tighter leading-[0.9] mb-12">
                  Chasing the <br />{" "}
                  <span className="bg-gradient-to-r from-indigo-400 to-pink-400 bg-clip-text text-transparent">
                    Luminous Silence.
                  </span>
                </h1>

                <div className="aspect-[21/9] w-full rounded-[2rem] sm:rounded-[4rem] overflow-hidden mb-16 shadow-2xl border border-white/10 group">
                  <img
                    src="https://images.unsplash.com/photo-1497215728101-856f4ea42174?auto=format&fit=crop&q=80&w=1200"
                    alt="Design Concept"
                    className="w-full h-full object-cover group-hover:scale-105 transition-transform duration-[3000ms]"
                  />
                </div>

                <div className="max-w-3xl mx-auto space-y-12 text-lg sm:text-2xl text-slate-300 leading-relaxed font-light text-left">
                  <div className="bg-white/5 backdrop-blur-md p-8 sm:p-12 rounded-[2rem] border border-white/10 shadow-xl">
                    <p className="mb-8">
                      In the heart of bustling{" "}
                      <span className="text-white font-bold">Dhaka</span>, where
                      the noise of a thousand lives never truly sleeps,{" "}
                      <span className="text-indigo-400 font-bold">
                        LUMINAST
                      </span>{" "}
                      was born from a quiet rebellion.
                    </p>
                    <p className="mb-8 italic border-l-4 border-indigo-500 pl-6 text-slate-400">
                      "I realized that we don't just use objects; we live with
                      them. A chair isn't just wood and fabric; it's the anchor
                      for your creative flow. A headphone isn't just a speaker;
                      it's your boundary against the world."
                    </p>
                    <p>
                      We traveled from the leather hubs of Hazaribagh to the
                      artisan workshops of Sylhet, seeking something that didn't
                      exist in our markets: **Essential Permanence.** We wanted
                      to build a brand for Bangladesh that could stand alongside
                      the design boutiques of Tokyo or Stockholm.
                    </p>
                  </div>

                  <div className="text-center pt-8">
                    <button
                      onClick={goHome}
                      className="bg-white text-slate-950 px-12 py-6 rounded-full font-black text-lg hover:bg-indigo-400 transition-all flex items-center justify-center gap-4 mx-auto group"
                    >
                      Explore Collection{" "}
                      <Icon
                        name="arrowRight"
                        className="group-hover:translate-x-2 transition-transform w-6 h-6"
                      />
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </section>
        )}
      </div>

      {/* Cart Drawer */}
      {isCartOpen && (
        <div className="fixed inset-0 z-[60] overflow-hidden">
          <div
            className="absolute inset-0 bg-slate-950/40 backdrop-blur-md"
            onClick={() => setIsCartOpen(false)}
          />
          <div className="absolute right-0 top-0 bottom-0 w-full xs:max-w-md bg-white shadow-2xl flex flex-col animate-in slide-in-from-right duration-500">
            <div className="p-6 sm:p-8 border-b border-slate-100 flex items-center justify-between">
              <h2 className="text-xl sm:text-2xl font-black tracking-tight uppercase">
                Your Bag ({cartItemsCount})
              </h2>
              <button
                onClick={() => setIsCartOpen(false)}
                className="p-2 hover:bg-slate-100 rounded-full transition-colors text-slate-400"
              >
                <Icon name="x" className="w-6 h-6" />
              </button>
            </div>
            <div className="flex-grow overflow-y-auto p-6 sm:p-8 space-y-6 sm:space-y-8 no-scrollbar">
              {cart.length === 0 ? (
                <div className="h-full flex flex-col items-center justify-center text-slate-300">
                  <Icon
                    name="shoppingBag"
                    className="w-16 h-16 sm:w-20 sm:h-20 mb-6 text-slate-100"
                  />
                  <p className="text-lg sm:text-xl font-bold text-slate-400 text-center">
                    Your bag is empty
                  </p>
                </div>
              ) : (
                cart.map((item) => (
                  <div key={item.id} className="flex gap-4 sm:gap-6">
                    <div className="w-20 h-24 sm:w-24 sm:h-32 rounded-xl bg-slate-100 overflow-hidden shrink-0 shadow-sm border border-slate-100">
                      <img
                        src={item.image}
                        alt={item.name}
                        className="w-full h-full object-cover"
                      />
                    </div>
                    <div className="flex flex-col flex-grow justify-between py-1">
                      <div>
                        <h4 className="font-bold text-slate-900 text-sm sm:text-base leading-tight mb-1">
                          {item.name}
                        </h4>
                        <p className="text-[9px] sm:text-[10px] font-black text-indigo-600 uppercase tracking-widest">
                          {item.category}
                        </p>
                      </div>
                      <div className="flex items-center justify-between">
                        <div className="flex items-center bg-slate-50 rounded-lg p-1 border border-slate-200">
                          <button
                            onClick={() => updateQuantity(item.id, -1)}
                            className="w-6 h-6 sm:w-8 sm:h-8 flex items-center justify-center hover:bg-white rounded-md transition-colors"
                          >
                            <Icon
                              name="minus"
                              className="w-3 h-3 sm:w-3.5 sm:h-3.5"
                            />
                          </button>
                          <span className="font-bold w-6 sm:w-8 text-center text-xs sm:text-sm">
                            {item.quantity}
                          </span>
                          <button
                            onClick={() => updateQuantity(item.id, 1)}
                            className="w-6 h-6 sm:w-8 sm:h-8 flex items-center justify-center hover:bg-white rounded-md transition-colors"
                          >
                            <Icon
                              name="plus"
                              className="w-3 h-3 sm:w-3.5 sm:h-3.5"
                            />
                          </button>
                        </div>
                        <div className="flex items-center gap-0.5">
                          <Icon
                            name="taka"
                            className="w-3 h-3 text-slate-400 font-black"
                          />
                          <p className="font-black text-slate-900 text-sm sm:text-base">
                            {formatPrice(item.price * item.quantity)}
                          </p>
                        </div>
                      </div>
                    </div>
                  </div>
                ))
              )}
            </div>
            {cart.length > 0 && (
              <div className="p-6 sm:p-8 border-t border-slate-100 space-y-4 sm:space-y-6">
                <div className="flex justify-between items-center text-2xl sm:text-3xl font-black tracking-tighter uppercase">
                  <span>Total</span>
                  <div className="flex items-center gap-1.5">
                    <Icon
                      name="taka"
                      className="w-7 h-7 sm:w-9 sm:h-9 text-indigo-600 font-black"
                    />
                    <span className="text-indigo-600">
                      {formatPrice(cartTotal + (cartTotal > 10000 ? 0 : 150))}
                    </span>
                  </div>
                </div>
                <button
                  onClick={() => {
                    setIsCartOpen(false);
                    setIsCheckoutOpen(true);
                  }}
                  className="w-full bg-slate-900 text-white py-4 sm:py-6 rounded-2xl font-black uppercase text-[10px] tracking-widest hover:bg-indigo-600 transition-all shadow-xl active:scale-95"
                >
                  Confirm & Checkout
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Checkout Modal */}
      {isCheckoutOpen && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center p-4">
          <div
            className="absolute inset-0 bg-slate-950/60 backdrop-blur-md"
            onClick={() => !isSubmitting && setIsCheckoutOpen(false)}
          />
          <div className="relative bg-white w-full max-w-2xl rounded-[1.5rem] sm:rounded-[3rem] shadow-2xl overflow-hidden animate-in zoom-in duration-300 max-h-[90vh] flex flex-col">
            {orderStatus === "success" ? (
              <div className="p-8 sm:p-16 text-center space-y-6 sm:space-y-8 overflow-y-auto">
                <div className="w-16 h-16 sm:w-24 sm:h-24 bg-green-50 text-green-500 rounded-full flex items-center justify-center mx-auto ring-8 ring-green-100">
                  <Icon
                    name="checkCircle"
                    className="w-10 h-10 sm:w-16 sm:h-16"
                  />
                </div>
                <div className="space-y-2">
                  <h2 className="text-3xl sm:text-4xl font-black text-slate-900 tracking-tighter uppercase">
                    Order Reserved!
                  </h2>
                  <p className="text-indigo-600 text-sm sm:text-base font-black tracking-widest uppercase">
                    ID: {lastOrderId}
                  </p>
                </div>
                <p className="text-slate-500 text-sm sm:text-lg leading-relaxed px-4">
                  Our concierge will contact{" "}
                  <span className="font-bold text-slate-900">
                    {formData.phone}
                  </span>{" "}
                  within 24 hours.
                </p>
                <button
                  onClick={() => {
                    setOrderStatus(null);
                    setIsCheckoutOpen(false);
                    goHome();
                  }}
                  className="w-full bg-slate-900 text-white py-4 sm:py-6 rounded-xl font-black uppercase text-[10px] tracking-widest hover:bg-indigo-600 transition-all shadow-xl active:scale-95"
                >
                  Return to Boutique
                </button>
              </div>
            ) : isSubmitting ? (
              <div className="p-12 sm:p-24 text-center space-y-10 animate-in fade-in duration-500">
                <div className="relative w-32 h-32 sm:w-48 sm:h-48 mx-auto">
                  <svg className="w-full h-full transform -rotate-90">
                    <circle
                      cx="50%"
                      cy="50%"
                      r="45%"
                      stroke="currentColor"
                      strokeWidth="8"
                      fill="transparent"
                      className="text-slate-100"
                    />
                    <circle
                      cx="50%"
                      cy="50%"
                      r="45%"
                      stroke="currentColor"
                      strokeWidth="8"
                      fill="transparent"
                      strokeDasharray="283"
                      strokeDashoffset={283 - (283 * progress) / 100}
                      className="text-indigo-600 transition-all duration-300 ease-out"
                      strokeLinecap="round"
                    />
                  </svg>
                  <div className="absolute inset-0 flex items-center justify-center">
                    <span className="text-2xl sm:text-4xl font-black text-slate-900">
                      {Math.round(progress)}%
                    </span>
                  </div>
                </div>
                <div className="space-y-2 px-4">
                  <h3 className="text-xl sm:text-2xl font-black uppercase tracking-tighter">
                    Syncing Order Data
                  </h3>
                  <p className="text-slate-400 font-bold text-[9px] sm:text-[10px] uppercase tracking-widest">
                    Securing your request in our system...
                  </p>
                </div>
              </div>
            ) : (
              <div className="flex flex-col md:flex-row h-full overflow-hidden">
                <div className="md:w-5/12 bg-slate-50 p-6 sm:p-10 hidden md:flex flex-col overflow-y-auto no-scrollbar">
                  <h2 className="text-xl sm:text-2xl font-black mb-6 sm:mb-8 tracking-tight uppercase">
                    Summary
                  </h2>
                  <div className="space-y-6 flex-grow">
                    {cart.map((item) => (
                      <div key={item.id} className="flex gap-4">
                        <div className="w-14 h-16 rounded-xl overflow-hidden bg-white shrink-0 shadow-sm border border-slate-100">
                          <img
                            src={item.image}
                            className="w-full h-full object-cover"
                          />
                        </div>
                        <div className="text-[11px]">
                          <p className="font-bold text-slate-900 leading-tight mb-1">
                            {item.name}
                          </p>
                          <p className="text-slate-400 font-bold text-[9px] uppercase tracking-widest">
                            Qty {item.quantity}
                          </p>
                          <div className="flex items-center gap-0.5">
                            <Icon
                              name="taka"
                              className="w-3 h-3 text-slate-400 font-black"
                            />
                            <p className="font-black mt-1 text-xs">
                              {formatPrice(item.price * item.quantity)}
                            </p>
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>
                  <div className="mt-8 pt-6 border-t border-slate-200">
                    <div className="flex justify-between items-center text-base sm:text-lg font-black uppercase tracking-tighter">
                      <span>Total</span>
                      <div className="flex items-center gap-1">
                        <Icon
                          name="taka"
                          className="w-4 h-4 text-indigo-600 font-black"
                        />
                        <span className="text-indigo-600">
                          {formatPrice(
                            cartTotal + (cartTotal > 10000 ? 0 : 150),
                          )}
                        </span>
                      </div>
                    </div>
                  </div>
                </div>

                <div className="flex-grow p-6 sm:p-10 overflow-y-auto no-scrollbar">
                  <div className="flex justify-between items-center mb-6 sm:mb-8">
                    <h2 className="text-2xl sm:text-3xl font-black tracking-tight uppercase">
                      Delivery
                    </h2>
                    <button
                      onClick={() => setIsCheckoutOpen(false)}
                      className="text-slate-300 hover:text-slate-900 transition-colors p-1"
                    >
                      <Icon name="x" className="w-5 h-5 sm:w-6 sm:h-6" />
                    </button>
                  </div>
                  <form
                    onSubmit={handleCheckout}
                    className="space-y-5 sm:space-y-6 pb-4"
                  >
                    <div>
                      <label className="block text-[9px] font-black text-slate-400 uppercase tracking-widest mb-1.5 ml-1">
                        Full Name
                      </label>
                      <input
                        required
                        type="text"
                        className="w-full bg-slate-50 px-4 py-3 rounded-xl border-none ring-1 ring-slate-200 focus:ring-2 focus:ring-indigo-600 transition-all font-bold outline-none text-sm"
                        placeholder="Your Name"
                        value={formData.name}
                        onChange={(e) =>
                          setFormData({ ...formData, name: e.target.value })
                        }
                      />
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                      <div>
                        <label className="block text-[9px] font-black text-slate-400 uppercase tracking-widest mb-1.5 ml-1">
                          Phone
                        </label>
                        <input
                          required
                          type="tel"
                          className={`w-full bg-slate-50 px-4 py-3 rounded-xl border-none ring-1 transition-all font-bold outline-none text-sm ${
                            phoneError
                              ? "ring-red-400"
                              : "ring-slate-200 focus:ring-indigo-600"
                          }`}
                          placeholder="01XXXXXXXXX"
                          value={formData.phone}
                          onChange={handlePhoneChange}
                        />
                        {phoneError && (
                          <p className="text-[8px] text-red-500 font-bold mt-1.5 ml-1 uppercase">
                            {phoneError}
                          </p>
                        )}
                      </div>
                      <div>
                        <label className="block text-[9px] font-black text-slate-400 uppercase tracking-widest mb-1.5 ml-1">
                          Division
                        </label>
                        <select
                          required
                          className="w-full bg-slate-50 px-4 py-3 rounded-xl border-none ring-1 ring-slate-200 focus:ring-2 focus:ring-indigo-600 transition-all font-bold outline-none appearance-none text-sm"
                          value={formData.division}
                          onChange={(e) =>
                            setFormData({
                              ...formData,
                              division: e.target.value,
                              district: "",
                            })
                          }
                        >
                          <option value="">Select Division</option>
                          {Object.keys(BD_GEOGRAPHY).map((div) => (
                            <option key={div} value={div}>
                              {div}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>
                    {formData.division && (
                      <div className="animate-in fade-in slide-in-from-top-2 duration-300">
                        <label className="block text-[9px] font-black text-slate-400 uppercase tracking-widest mb-1.5 ml-1">
                          District
                        </label>
                        <select
                          required
                          className="w-full bg-slate-50 px-4 py-3 rounded-xl border-none ring-1 ring-slate-200 focus:ring-2 focus:ring-indigo-600 transition-all font-bold outline-none appearance-none text-sm"
                          value={formData.district}
                          onChange={(e) =>
                            setFormData({
                              ...formData,
                              district: e.target.value,
                            })
                          }
                        >
                          <option value="">Select District</option>
                          {BD_GEOGRAPHY[formData.division].map((dist) => (
                            <option key={dist} value={dist}>
                              {dist}
                            </option>
                          ))}
                        </select>
                      </div>
                    )}
                    <div>
                      <label className="block text-[9px] font-black text-slate-400 uppercase tracking-widest mb-1.5 ml-1">
                        Street Address
                      </label>
                      <textarea
                        required
                        rows="2"
                        className="w-full bg-slate-50 px-4 py-3 rounded-xl border-none ring-1 ring-slate-200 focus:ring-2 focus:ring-indigo-600 transition-all font-bold outline-none resize-none text-sm"
                        placeholder="House/Flat/Road Details"
                        value={formData.address}
                        onChange={(e) =>
                          setFormData({ ...formData, address: e.target.value })
                        }
                      ></textarea>
                    </div>

                    <div className="md:hidden bg-slate-50 p-4 rounded-xl flex justify-between items-center mb-2 border border-slate-100">
                      <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
                        Total Pay
                      </span>
                      <div className="flex items-center gap-1">
                        <Icon
                          name="taka"
                          className="w-4 h-4 text-indigo-600 font-black"
                        />
                        <span className="text-lg font-black text-indigo-600">
                          {formatPrice(
                            cartTotal + (cartTotal > 10000 ? 0 : 150),
                          )}
                        </span>
                      </div>
                    </div>

                    <button
                      disabled={isSubmitting || phoneError}
                      type="submit"
                      className="w-full bg-indigo-600 text-white py-4 sm:py-5 rounded-xl font-black text-[10px] sm:text-xs uppercase tracking-widest hover:bg-slate-900 transition-all shadow-xl shadow-indigo-100 disabled:opacity-50 flex items-center justify-center gap-3 active:scale-95"
                    >
                      Confirm Reservation{" "}
                      <Icon
                        name="arrowRight"
                        className="w-3.5 h-3.5 sm:w-4 sm:h-4"
                      />
                    </button>
                  </form>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Trust Badges */}
      <section className="bg-white py-16 sm:py-24 border-y border-slate-100">
        <div className="max-w-7xl mx-auto px-4 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-12 sm:gap-16 text-center">
          <div className="flex flex-col items-center group">
            <div className="w-16 h-16 sm:w-20 sm:h-20 bg-indigo-50 text-indigo-600 rounded-[1.5rem] flex items-center justify-center mb-6 shadow-xl shadow-indigo-50 group-hover:scale-110 transition-transform">
              <Icon name="truck" className="w-8 h-8 sm:w-10 sm:h-10" />
            </div>
            <h4 className="text-xl sm:text-2xl font-black tracking-tight mb-2 uppercase">
              Nationwide Shipping
            </h4>
            <p className="text-slate-400 font-medium text-sm px-6 leading-relaxed">
              Secure and tracked delivery across all 64 districts in Bangladesh.
            </p>
          </div>
          <div className="flex flex-col items-center group">
            <div className="w-16 h-16 sm:w-20 sm:h-20 bg-pink-50 text-pink-600 rounded-[1.5rem] flex items-center justify-center mb-6 shadow-xl shadow-pink-50 group-hover:scale-110 transition-transform">
              <Icon name="shieldCheck" className="w-8 h-8 sm:w-10 sm:h-10" />
            </div>
            <h4 className="text-xl sm:text-2xl font-black tracking-tight mb-2 uppercase">
              Curated Quality
            </h4>
            <p className="text-slate-400 font-medium text-sm px-6 leading-relaxed">
              Every piece is handpicked and hand-checked before it reaches your
              door.
            </p>
          </div>
          <div className="flex flex-col items-center group sm:col-span-2 lg:col-span-1">
            <div className="w-16 h-16 sm:w-20 sm:h-20 bg-blue-50 text-blue-600 rounded-[1.5rem] flex items-center justify-center mb-6 shadow-xl shadow-blue-50 group-hover:scale-110 transition-transform">
              <Icon name="heart" className="w-8 h-8 sm:w-10 sm:h-10" />
            </div>
            <h4 className="text-xl sm:text-2xl font-black tracking-tight mb-2 uppercase">
              Personal Support
            </h4>
            <p className="text-slate-400 font-medium text-sm px-6 leading-relaxed">
              Not a bot. Speak directly to our specialist team for any help.
            </p>
          </div>
        </div>
      </section>

      {/* Footer */}
      <footer className="bg-slate-950 text-slate-500 py-16 sm:py-32 px-4 sm:px-6">
        <div className="max-w-7xl mx-auto">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-12 mb-16">
            <div className="col-span-1 sm:col-span-2 space-y-6">
              <button
                onClick={goHome}
                className="flex items-center gap-3 text-white group"
              >
                <div className="bg-indigo-600 p-2 rounded-xl group-hover:bg-indigo-500 transition-colors">
                  <Icon name="shoppingBag" className="w-5 h-5" />
                </div>
                <span className="font-black text-3xl tracking-tighter uppercase">
                  Luminast
                </span>
              </button>
              <p className="text-lg max-w-sm font-medium leading-relaxed">
                Defining modern aesthetics for the conscious consumer in
                Bangladesh.
              </p>
            </div>
            <div className="space-y-6">
              <h5 className="text-white font-black uppercase text-[10px] tracking-[0.3em]">
                Boutique
              </h5>
              <ul className="space-y-4 text-xs font-black uppercase tracking-widest">
                <li>
                  <button
                    onClick={goHome}
                    className="hover:text-white transition-colors"
                  >
                    Catalog
                  </button>
                </li>
                <li>
                  <button
                    onClick={() => {
                      setView("story");
                      setSelectedProduct(null);
                    }}
                    className="hover:text-white transition-colors"
                  >
                    Our Story
                  </button>
                </li>
              </ul>
            </div>
            <div className="space-y-6">
              <h5 className="text-white font-black uppercase text-[10px] tracking-[0.3em]">
                Connect
              </h5>
              <ul className="space-y-4 text-xs font-black uppercase tracking-widest text-left">
                <li>
                  <a
                    href="mailto:hello@luminast.com"
                    className="hover:text-white block"
                  >
                    Email Us
                  </a>
                </li>
                <li>
                  <a href="#" className="hover:text-white block">
                    WhatsApp
                  </a>
                </li>
              </ul>
            </div>
          </div>
          <div className="pt-8 border-t border-slate-900 flex flex-col md:flex-row justify-between items-center gap-6">
            <p className="text-[9px] sm:text-[10px] font-black uppercase tracking-[0.2em]">
              © 2024 Luminast Bangladesh
            </p>
            <p className="text-[9px] sm:text-[10px] font-black uppercase tracking-[0.2em] text-slate-800 hidden md:block">
              Handcrafted with Pride
            </p>
          </div>
        </div>
      </footer>
    </div>
  );
}
